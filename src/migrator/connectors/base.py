from __future__ import annotations

import json
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from typing import Any

from ..config import UserMapping

# Canonical workload names a source may advertise in `capabilities`.
WORKLOADS = frozenset({"mail", "files", "contacts", "calendar"})


# --------------------------------------------------------------------------- #
# Replayable message state (read/unread, follow-up flag, categories).
#
# A connector that can re-list already-migrated mail stamps this fingerprint on
# each message (`SourceMessage.state_hash`). The mail job records it at import
# and, on a delta pass, compares the source's current fingerprint against the
# recorded one: only what changed *at the source* is re-applied, so a change
# the user made in the new mailbox is never overwritten by an unchanged source.
# --------------------------------------------------------------------------- #
def mail_state_hash(is_read: bool, is_flagged: bool, categories: list[str]) -> str:
    return json.dumps(
        [int(is_read), int(is_flagged), sorted(categories)],
        separators=(",", ":"), ensure_ascii=False,
    )


def parse_mail_state(value: str | None) -> tuple[bool, bool, list[str]] | None:
    """Inverse of mail_state_hash; None for anything else (e.g. the Message-ID
    older rows stored in the same column)."""
    try:
        read, flagged, categories = json.loads(value or "")
        return bool(read), bool(flagged), [str(c) for c in categories]
    except (ValueError, TypeError):
        return None


# --------------------------------------------------------------------------- #
# Normalized, destination-ready items.
#
# A source connector is responsible for translating its native data model into
# these shapes (including the Microsoft Graph request bodies for contacts and
# events). Workload jobs are therefore source-agnostic: they iterate items,
# check idempotency, and hand bodies/MIME straight to the Graph writers.
# --------------------------------------------------------------------------- #
@dataclass
class SourceMessage:
    source_id: str
    raw_mime: bytes  # RFC822 bytes; empty in inventory mode
    folder_paths: list[str]  # destination folder placement(s), "\\"-separated paths
    categories: list[str] = field(default_factory=list)
    is_read: bool = True
    is_flagged: bool = False
    dedup_hash: str = ""  # Message-ID or equivalent, used as source_hash
    # mail_state_hash(...) of the fields above, set by connectors whose delta
    # re-lists migrated mail; recorded as source_hash in place of dedup_hash and
    # compared on the next delta to replay read/flag/category changes.
    state_hash: str = ""
    # Inventory/reporting metadata:
    subject: str = ""
    size_bytes: int | str = ""
    date: str = ""
    sender: str = ""
    # Set by the connector when the raw message could not be read from the
    # source (transient error): the job fails just this item and holds the
    # cursor instead of the whole mailbox run aborting mid-enumeration.
    fetch_error: str = ""
    # Lazy body. When set, `raw_mime` starts empty and the job calls this only
    # for a message it is actually going to import (after the idempotency
    # check), so a re-run does not download mail that is already migrated.
    # Returns None when the message no longer exists at the source; raises when
    # it could not be read (the job fails just that item).
    load_mime: Callable[[], bytes | None] | None = field(default=None, repr=False, compare=False)


@dataclass
class SourceFile:
    source_id: str
    name: str
    mime_type: str
    parent_id: str | None
    is_folder: bool
    size: int | str = ""
    modified_time: str = ""
    content_hash: str | None = None
    # Resolved by the connector so jobs/inventory need no source-specific logic:
    action: str = "migrate"  # migrate | export | skip | create-folder
    export_ext: str | None = None  # appended to name when action == "export"
    notes: str = ""
    source_path: str = ""  # human-readable path, for inventory only
    drive_root: str = ""  # connector-internal: which source drive to fetch content from


@dataclass
class SourceContact:
    source_id: str
    graph_body: dict[str, Any]  # ready for microsoft.contacts.create_contact
    folder_name: str = "Imported Contacts"
    # Opaque connector-specific reference to the contact's photo (empty = none);
    # resolved lazily via BaseSource.fetch_contact_photo().
    photo_ref: str = ""
    # Source-side change marker (People etag / Graph changeKey). A delta pass
    # PATCHes an already-migrated contact whose hash changed.
    source_hash: str = ""
    # Tombstone from an incremental sync: delete the migrated copy instead.
    is_deleted: bool = False
    # Inventory metadata:
    display_name: str = ""
    primary_email: str = ""


@dataclass
class CalendarRef:
    cal_id: str
    name: str
    # The user's own main calendar (Google "primary").
    primary: bool = False
    # A calendar another person shared with this user: the events in it are
    # that person's, whatever a per-event organizer flag says.
    shared: bool = False


@dataclass
class SourceEvent:
    source_id: str
    graph_body: dict[str, Any]  # ready for microsoft.calendar.create_event
    is_cancelled: bool = False
    # Set for a modified/cancelled single occurrence of a recurring series: the
    # series master's source id plus the occurrence's original start (full ISO
    # with offset, or bare "YYYY-MM-DD" for all-day). The calendar job applies
    # these onto the migrated series instead of creating standalone events.
    master_source_id: str = ""
    original_start: str = ""
    # Source-side change marker (Calendar etag / Graph changeKey); see SourceContact.
    source_hash: str = ""
    # Inventory metadata:
    subject: str = ""
    modified_time: str = ""
    notes: str = ""
    # Whether the user whose calendar is being read organised this event, as
    # opposed to being invited to it or seeing it in a calendar shared with
    # them; None when the source does not say (a cancelled-occurrence stub).
    # Inventory only: whatever is created at the destination gets the mailbox
    # owner as its organizer.
    is_organizer: bool | None = None
    # Who organised the event, as the source names them (`{"name", "address"}`,
    # the shape of a Graph emailAddress), and the join link of the conference
    # attached to it, whatever the provider. Neither is part of `graph_body`:
    # the calendar job uses them when it migrates the event without invitees.
    organizer: dict[str, str] | None = None
    online_meeting_url: str = ""


@dataclass
class SharedDriveRef:
    drive_id: str
    name: str


class BaseSource:
    """Base class for source connectors.

    Concrete sources advertise supported workloads via `capabilities` and
    implement only the corresponding methods. Cursor state captured during
    iteration is exposed via `get_last_cursor()` so jobs can persist it for the
    next delta pass. Methods left unimplemented raise NotImplementedError, which
    only happens if a job runs a workload the source did not advertise.
    """

    capabilities: set[str] = set()

    def __init__(self) -> None:
        self._cursors: dict[str, str] = {}
        self._expected: dict[str, int | None] = {}

    # -- progress plumbing -------------------------------------------------- #
    def _set_expected(self, key: str, count: int | None) -> None:
        self._expected[key] = count

    def expected_total(self, key: str) -> int | None:
        """About how many items the listing most recently started for `key`
        (the cursor keys: "mail", "calendar:<cal_id>", ...) will yield, when the
        source could tell cheaply; None when it could not.

        An estimate for the progress display. Never use it to decide what to
        migrate: only the listing itself says what is there."""
        return self._expected.get(key)

    # -- cursor plumbing ---------------------------------------------------- #
    def _set_cursor(self, key: str, value: str | None) -> None:
        if value:
            self._cursors[key] = value

    def get_last_cursor(self, key: str) -> str | None:
        """Cursor captured during the most recent iteration for `key`.

        `key` is the workload name (e.g. "mail") or a workload-scoped key such
        as "calendar:<cal_id>".
        """
        return self._cursors.get(key)

    def check_account(self, user: UserMapping) -> None:  # noqa: B027 - optional override
        """Raise `microsoft.accounts.AccountNotReady` when `user.source_id` cannot
        be read from this source. Called once per user before the job starts, so
        a mistyped account is one line rather than a failure inside a listing.
        No-op for sources that have no cheap way to tell."""

    def account_id(self, user: UserMapping) -> str | None:
        """An id of `user`'s source account that stays the same when the account
        is renamed (a directory object id), once `check_account` has run; None
        for a source that has none. It is what lets a mapping whose `source_id`
        changed be recognised as already migrated (`state/accounts.py`)."""
        return None

    def close(self) -> None:  # noqa: B027 - optional override
        """Release any connections/clients. No-op by default."""

    def __enter__(self) -> BaseSource:
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    # -- mail --------------------------------------------------------------- #
    def iter_messages(self, user: UserMapping, since: str | None) -> Iterator[SourceMessage]:
        raise NotImplementedError

    def inventory_messages(self, user: UserMapping) -> Iterator[SourceMessage]:
        raise NotImplementedError

    # -- files -------------------------------------------------------------- #
    def iter_files(self, user: UserMapping, since: str | None) -> Iterator[SourceFile]:
        raise NotImplementedError

    def fetch_file(self, user: UserMapping, f: SourceFile) -> tuple[bytes, str]:
        """Return (content_bytes, final_name). final_name may differ from f.name
        when a native document is exported (extension appended)."""
        raise NotImplementedError

    def inventory_files(self, user: UserMapping) -> Iterator[SourceFile]:
        raise NotImplementedError

    def list_shared_drives(self, user: UserMapping) -> list[SharedDriveRef]:
        raise NotImplementedError

    def iter_shared_drive_files(
        self, user: UserMapping, drive: SharedDriveRef, since: str | None = None
    ) -> Iterator[SourceFile]:
        raise NotImplementedError

    def resolve_site_drive(self, site_ref: str) -> tuple[str, str]:
        """Resolve a SharePoint site address to (site_id, default_library_drive_id)."""
        raise NotImplementedError

    def iter_site_files(self, drive_id: str, since: str | None) -> Iterator[SourceFile]:
        """Iterate files in a SharePoint document-library drive."""
        raise NotImplementedError

    # -- contacts ----------------------------------------------------------- #
    def iter_contacts(self, user: UserMapping, since: str | None) -> Iterator[SourceContact]:
        raise NotImplementedError

    def inventory_contacts(self, user: UserMapping) -> Iterator[SourceContact]:
        raise NotImplementedError

    def fetch_contact_photo(self, user: UserMapping, contact: SourceContact) -> bytes | None:
        """Resolve `contact.photo_ref` to image bytes, or None. Best-effort —
        photo fidelity must never fail a contact migration. Default: no photos."""
        return None

    # -- calendar ----------------------------------------------------------- #
    def list_calendars(self, user: UserMapping) -> list[CalendarRef]:
        raise NotImplementedError

    def iter_events(
        self, user: UserMapping, cal: CalendarRef, since: str | None
    ) -> Iterator[SourceEvent]:
        raise NotImplementedError
