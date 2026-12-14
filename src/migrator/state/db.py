from __future__ import annotations

from collections.abc import Generator
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, NamedTuple

from sqlalchemy import String, create_engine, delete, event, func, literal, select, update
from sqlalchemy.dialects.sqlite import insert as sqlite_insert
from sqlalchemy.orm import Session, sessionmaker

from .models import AccountLink, Base, FolderMap, ItemMap, JobRun, SyncCursor

_engine = None
_SessionFactory = None


def init_db(db_path: Path) -> None:
    global _engine, _SessionFactory
    # The per-workload thread pools commit concurrently. Allow pooled
    # connections to cross threads (SQLAlchemy hands them to whichever worker
    # asks), wait out writer contention instead of raising "database is
    # locked", and use WAL so readers don't block the single writer.
    _engine = create_engine(
        f"sqlite:///{db_path}",
        echo=False,
        connect_args={"check_same_thread": False, "timeout": 30},
    )

    @event.listens_for(_engine, "connect")
    def _set_sqlite_pragmas(dbapi_conn: Any, _record: Any) -> None:
        cursor = dbapi_conn.cursor()
        cursor.execute("PRAGMA journal_mode=WAL")
        cursor.execute("PRAGMA synchronous=NORMAL")
        cursor.execute("PRAGMA busy_timeout=30000")
        cursor.close()

    Base.metadata.create_all(_engine)
    _SessionFactory = sessionmaker(bind=_engine)


@contextmanager
def session_scope() -> Generator[Session, None, None]:
    if _SessionFactory is None:
        raise RuntimeError("DB not initialised — call init_db() first")
    session: Session = _SessionFactory()
    try:
        yield session
        session.commit()
    except Exception:
        session.rollback()
        raise
    finally:
        session.close()


# ── item_map helpers ──────────────────────────────────────────────────────────

def count_failed_items_since(session: Session, since: datetime) -> int:
    """Failed ItemMap rows touched at/after `since` (naive UTC, matching the
    CURRENT_TIMESTAMP the columns store). Used for CLI exit codes.

    SQLite compares these as strings. CURRENT_TIMESTAMP is "YYYY-MM-DD HH:MM:SS"
    while a bound datetime renders with a ".ffffff" suffix, so a row stamped in
    the same second as the run start would sort *before* it and be missed.
    Compare against a literal in the stored format instead."""
    since_text = since.strftime("%Y-%m-%d %H:%M:%S")
    count: int = session.execute(
        select(func.count())
        .select_from(ItemMap)
        .where(
            ItemMap.status == "failed",
            ItemMap.updated_at >= literal(since_text, String),
        )
    ).scalar_one()
    return count


# How `mail_job` words, in the `last_error` of a `done` mail row, what the
# migrated message does not carry itself. Rows written before the second one
# existed use the first, so it must keep reading exactly like this.
NOTE_LEFT_OUT = "attachment(s) over 3 MB left out: "
NOTE_SAVED = "attachment(s) over 3 MB saved to OneDrive folder "


def _count_noted(session: Session, wording: str) -> int:
    count: int = session.execute(
        select(func.count())
        .select_from(ItemMap)
        .where(
            ItemMap.workload == "mail",
            ItemMap.status == "done",
            ItemMap.last_error.contains(wording, autoescape=True),
        )
    ).scalar_one()
    return count


def count_items_left_incomplete(session: Session) -> int:
    """Migrated mail that is missing something the destination could not take
    (an attachment over 3 MB in a cloud without upload sessions) and that is
    nowhere else at the destination either: `done`, with what was left out in
    `last_error`."""
    return _count_noted(session, NOTE_LEFT_OUT)


def count_items_kept_elsewhere(session: Session) -> int:
    """Migrated mail with an attachment that is in the owner's OneDrive
    instead of in the message (`oversize_attachments: onedrive`)."""
    return _count_noted(session, NOTE_SAVED)


def is_done(session: Session, user_email: str, workload: str, source_id: str) -> bool:
    row = session.execute(
        select(ItemMap.status)
        .where(
            ItemMap.user_email == user_email,
            ItemMap.workload == workload,
            ItemMap.source_id == source_id,
        )
    ).scalar_one_or_none()
    return row == "done"


def upsert_item(
    session: Session,
    user_email: str,
    workload: str,
    source_id: str,
    *,
    source_hash: str | None = None,
    dest_id: str | None = None,
    status: str = "pending",
    attempts: int = 0,
    last_error: str | None = None,
) -> None:
    stmt = sqlite_insert(ItemMap).values(
        user_email=user_email,
        workload=workload,
        source_id=source_id,
        source_hash=source_hash,
        dest_id=dest_id,
        status=status,
        attempts=attempts,
        last_error=last_error,
    )
    stmt = stmt.on_conflict_do_update(
        index_elements=["user_email", "workload", "source_id"],
        set_={
            "source_hash": stmt.excluded.source_hash,
            "dest_id": stmt.excluded.dest_id,
            "status": stmt.excluded.status,
            "attempts": stmt.excluded.attempts,
            "last_error": stmt.excluded.last_error,
            # ON CONFLICT DO UPDATE bypasses Column.onupdate, so stamp it here —
            # count_failed_items_since() (the CLI exit code) keys off this.
            "updated_at": func.now(),
        },
    )
    session.execute(stmt)


class ItemState(NamedTuple):
    status: str
    dest_id: str | None
    source_hash: str | None
    # Why a failed item failed. On a `done` mail item: what was left out of
    # the migrated copy (see count_items_left_incomplete).
    last_error: str | None = None


def get_item_state(
    session: Session, user_email: str, workload: str, source_id: str
) -> ItemState | None:
    """Status, destination id, source hash and note of an item, or None if never seen.

    A non-null `dest_id` means the item exists at the destination regardless of
    `status` (an update that failed keeps its dest_id), so callers PATCH it
    rather than creating a duplicate."""
    row = session.execute(
        select(
            ItemMap.status, ItemMap.dest_id, ItemMap.source_hash, ItemMap.last_error
        ).where(
            ItemMap.user_email == user_email,
            ItemMap.workload == workload,
            ItemMap.source_id == source_id,
        )
    ).one_or_none()
    return ItemState(*row) if row else None


def get_dest_id(session: Session, user_email: str, workload: str, source_id: str) -> str | None:
    """dest_id of a successfully migrated item, else None."""
    return session.execute(
        select(ItemMap.dest_id).where(
            ItemMap.user_email == user_email,
            ItemMap.workload == workload,
            ItemMap.source_id == source_id,
            ItemMap.status == "done",
        )
    ).scalar_one_or_none()


def migrated_dest_ids(session: Session, user_email: str, workload: str) -> set[str]:
    """The destination id of every item of a user's workload that is `done`:
    the copies the migration itself knows about, as opposed to anything else a
    mailbox holds. An id is as it was when the item was created — a regular
    Outlook id changes when its owner moves the item to another folder."""
    found = session.execute(
        select(ItemMap.dest_id).where(
            ItemMap.user_email == user_email,
            ItemMap.workload == workload,
            ItemMap.status == "done",
            ItemMap.dest_id.is_not(None),
        )
    ).scalars()
    return {dest_id for dest_id in found if dest_id}


def recorded_event_ids(session: Session, user_email: str) -> set[str]:
    """The destination id of every calendar event the state database has a copy
    of for a user. The calendar job files events under one workload for each
    source calendar (`calendar:<id>`), and unlike mail a row that is not `done`
    still names a copy that exists: an update that failed keeps its `dest_id`,
    and the next pass PATCHes that event."""
    found = session.execute(
        select(ItemMap.dest_id).where(
            ItemMap.user_email == user_email,
            ItemMap.workload.startswith("calendar:", autoescape=True),
            ItemMap.dest_id.is_not(None),
        )
    ).scalars()
    return {dest_id for dest_id in found if dest_id}


def get_item_hash(session: Session, user_email: str, workload: str, source_id: str) -> str | None:
    return session.execute(
        select(ItemMap.source_hash)
        .where(
            ItemMap.user_email == user_email,
            ItemMap.workload == workload,
            ItemMap.source_id == source_id,
        )
    ).scalar_one_or_none()


# ── folder_map helpers ────────────────────────────────────────────────────────

def get_folder_dest(session: Session, user_email: str, workload: str, source_path: str) -> str | None:
    return session.execute(
        select(FolderMap.dest_id)
        .where(
            FolderMap.user_email == user_email,
            FolderMap.workload == workload,
            FolderMap.source_path == source_path,
        )
    ).scalar_one_or_none()


def get_folder(
    session: Session, user_email: str, workload: str, source_path: str
) -> tuple[str, str] | None:
    """(destination id, destination path) recorded for a source folder, or
    None. `get_folder_dest` is the id alone."""
    row = session.execute(
        select(FolderMap.dest_id, FolderMap.dest_path).where(
            FolderMap.user_email == user_email,
            FolderMap.workload == workload,
            FolderMap.source_path == source_path,
        )
    ).first()
    if row is None or not row[0]:
        return None
    return str(row[0]), str(row[1] or "")


def upsert_folder(
    session: Session,
    user_email: str,
    workload: str,
    source_path: str,
    dest_id: str,
    dest_path: str,
) -> None:
    existing = session.execute(
        select(FolderMap).where(
            FolderMap.user_email == user_email,
            FolderMap.workload == workload,
            FolderMap.source_path == source_path,
        )
    ).scalar_one_or_none()
    if existing:
        existing.dest_id = dest_id
        existing.dest_path = dest_path
    else:
        session.add(FolderMap(
            user_email=user_email,
            workload=workload,
            source_path=source_path,
            dest_id=dest_id,
            dest_path=dest_path,
        ))


# ── sync_cursor helpers ───────────────────────────────────────────────────────

def get_cursor(session: Session, user_email: str, workload: str) -> str | None:
    return session.execute(
        select(SyncCursor.cursor_value)
        .where(
            SyncCursor.user_email == user_email,
            SyncCursor.workload == workload,
        )
    ).scalar_one_or_none()


def save_cursor(session: Session, user_email: str, workload: str, cursor_value: str) -> None:
    stmt = sqlite_insert(SyncCursor).values(
        user_email=user_email,
        workload=workload,
        cursor_value=cursor_value,
    )
    stmt = stmt.on_conflict_do_update(
        index_elements=["user_email", "workload"],
        set_={"cursor_value": stmt.excluded.cursor_value, "updated_at": func.now()},
    )
    session.execute(stmt)


# ── a mapping's state as a whole (renamed accounts) ───────────────────────────

# What a pass leaves behind for a mapping. JobRun is only a log of runs: a row
# there does not mean anything was migrated.
_STATE_TABLES = (ItemMap, FolderMap, SyncCursor)


class StateConflict(RuntimeError):
    """State cannot be re-filed under a name that already has state of its own."""


def has_state(session: Session, user_email: str) -> bool:
    """True when a pass has recorded anything under exactly this name."""
    return any(
        session.execute(
            select(table.id).where(table.user_email == user_email).limit(1)
        ).first()
        for table in _STATE_TABLES
    )


def state_key(session: Session, name: str) -> str | None:
    """The spelling state is filed under for `name`, or None when there is none.

    Sign-in names are not case-sensitive but the `user_email` columns are, and
    the name is typed by hand a second time when an account is linked to its
    earlier one."""
    found: set[str] = set()
    for table in _STATE_TABLES:
        found.update(
            session.execute(
                select(table.user_email)
                .where(func.lower(table.user_email) == name.lower())
                .distinct()
            ).scalars()
        )
    if name in found:
        return name
    return found.pop() if len(found) == 1 else None


def rename_user(session: Session, old: str, new: str) -> int:
    """Re-file everything recorded under `old` under `new`; returns how many
    state rows moved. Raises StateConflict — moving nothing — when `new` already
    has state: two passes over one account cannot be merged."""
    if has_state(session, new):
        raise StateConflict(
            f"state is recorded under both '{old}' and '{new}', so the earlier migration "
            f"cannot be continued under '{new}': a pass has already run under that name. "
            "Remove previous_source_id to carry on under the new name alone, or restore "
            "the state database from before that pass."
        )
    moved = 0
    for table in _STATE_TABLES:
        moved += session.execute(
            select(func.count()).select_from(table).where(table.user_email == old)
        ).scalar_one()
    for model in (*_STATE_TABLES, JobRun):
        values: dict[str, Any] = {"user_email": new}
        if "updated_at" in model.__table__.c:
            # Not a change to the item: an UPDATE would otherwise stamp every row
            # "now" (Column.onupdate), and the CLI would count the old failures
            # among them as failures of this run.
            values["updated_at"] = model.__table__.c.updated_at
        session.execute(update(model).where(model.user_email == old).values(**values))
    session.execute(delete(AccountLink).where(AccountLink.user_email == old))
    return moved


def record_account(
    session: Session, user_email: str, source_account_id: str | None, dest_account_id: str | None
) -> None:
    """Remember the directory object ids a mapping's accounts resolved to."""
    session.merge(
        AccountLink(
            user_email=user_email,
            source_account_id=source_account_id,
            dest_account_id=dest_account_id,
        )
    )


def accounts_recorded_for(session: Session, source_account_id: str) -> list[AccountLink]:
    """Every mapping name this source account has been run under."""
    return list(
        session.execute(
            select(AccountLink).where(AccountLink.source_account_id == source_account_id)
        ).scalars()
    )
