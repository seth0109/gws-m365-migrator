"""Find, and on request remove, duplicate messages in destination mailboxes
(`migrator dedupe`). Mail only.

It reads the mailbox itself and nothing else, so it finds duplicates however
they got there: an import repeated by a second full pass, the incomplete
copies of earlier runs, a message that was both delivered and migrated.

**What counts as a duplicate.** Two messages are the same message when they
are in the *same folder* and have the same `internetMessageId` (the Message-ID
header, which the importer keeps), the same sent time and the same subject.
All three, deliberately:

- across folders the same Message-ID is normal and wanted: mail sent to
  yourself is in Sent Items and in the Inbox, and people file copies;
- a mailing list can hand back your own message under its Message-ID with a
  changed subject, and some senders reuse one Message-ID for different mail;
- a message without a Message-ID is never matched. Nothing is compared by
  subject and date alone.

**Which copy stays.** The one carrying the most attachment content: an
incomplete copy holds less than the complete one, and a migrated copy whose
large attachment was replaced by a note holds less than a delivered original.
Among copies that carry the same: the one the state database records as the
migrated copy (the one a delta's read/flag replay addresses), then the oldest.

**What happens to the others.** With `delete=True` they are moved to the
mailbox's Deleted Items, so each can be put back by its owner; without it the
same list is produced and nothing is changed. Deleted Items and the Outbox are
not searched. Only the destination tenant is contacted, and the state database
is read, never written: a recorded copy that is moved away leaves its record
pointing at an id that no longer exists, which the mail job already treats as
"the user moved it" and leaves alone.
"""
from __future__ import annotations

import logging
from collections.abc import Iterable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import httpx

from .config import Config, UserMapping
from .listing import DetailWriter
from .microsoft.graph_client import GraphClient
from .microsoft.mailbox import (
    DELETED_ITEMS,
    OUTBOX,
    Mailbox,
    attachment_bytes,
    iter_folder_messages,
    iter_mail_folders,
    move_to_deleted_items,
    resolve_mailboxes,
    well_known_folder_id,
)
from .state.db import migrated_dest_ids, session_scope

log = logging.getLogger(__name__)

KEEP = "keep"
REMOVE = "remove"  # without delete=True: would be moved to Deleted Items
REMOVED = "removed"  # moved to Deleted Items
GONE = "gone"  # no message at that id any more
FAILED = "failed"  # the move was refused

MOST_CONTENT = "has the most attachment content"
IS_RECORDED = "is the copy the migration recorded"
IS_OLDEST = "is the oldest copy"

CSV_COLUMNS = [
    "dest_user",
    "folder",
    "action",
    "why",
    "subject",
    "sent",
    "received",
    "created",
    "attachment_bytes",
    "recorded",
    "internet_message_id",
    "message_id",
]


@dataclass
class Copy:
    """One of several messages in a folder that are the same message."""

    id: str
    subject: str
    sent: str
    received: str
    created: str
    internet_message_id: str
    has_attachments: bool
    recorded: bool = False  # the state database has it as a migrated copy
    attachment_bytes: int = 0


@dataclass
class DedupeResult:
    """What `dedupe_mail` found and did, for the CLI to report."""

    mailboxes: int = 0  # accounts read to the end
    messages: int = 0  # messages listed in them
    duplicated: int = 0  # messages that are there more than once
    extra: int = 0  # the copies beyond the one that stays
    removed: int = 0  # of those, moved to Deleted Items
    gone: int = 0  # of those, no longer there when it came to moving them
    failed: int = 0  # of those, the move was refused
    failed_accounts: int = 0  # not found, or could not be read to the end
    # dest_id -> (messages there more than once, extra copies), where there are any
    by_user: dict[str, tuple[int, int]] = field(default_factory=dict)


def duplicate_groups(messages: Iterable[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    """The messages of one folder that are there more than once, one list for
    each such message (see the module text for the rule).

    A listing can return the same message twice; it is one message. Matching
    on anything but `id` there would call a message its own duplicate."""
    distinct: dict[str, dict[str, Any]] = {}
    for message in messages:
        distinct.setdefault(str(message["id"]), message)
    groups: dict[tuple[str, str, str], list[dict[str, Any]]] = {}
    for message in distinct.values():
        message_id = str(message.get("internetMessageId") or "").strip()
        if not message_id:
            continue
        key = (
            message_id,
            str(message.get("sentDateTime") or ""),
            " ".join(str(message.get("subject") or "").split()).casefold(),
        )
        groups.setdefault(key, []).append(message)
    return [group for group in groups.values() if len(group) > 1]


def choose(copies: list[Copy]) -> tuple[Copy, str]:
    """The copy that stays, and the first thing that sets it apart from the
    next best."""
    ranked = sorted(
        copies, key=lambda c: (-c.attachment_bytes, not c.recorded, c.created, c.id)
    )
    keep, runner_up = ranked[0], ranked[1]
    if keep.attachment_bytes > runner_up.attachment_bytes:
        return keep, MOST_CONTENT
    if keep.recorded and not runner_up.recorded:
        return keep, IS_RECORDED
    return keep, IS_OLDEST


def dedupe_mail(
    config: Config,
    gc: GraphClient,
    users: list[UserMapping] | None = None,
    *,
    delete: bool = False,
    detail: Path | None = None,
) -> DedupeResult:
    """List the duplicate messages in the mailboxes of `users` (all mappings
    when None) and which copy of each would stay; with `delete`, move the
    others to Deleted Items. `detail` is the CSV the list is written to."""
    result = DedupeResult()
    with DetailWriter(detail, CSV_COLUMNS) as rows:
        mailboxes, result.failed_accounts = resolve_mailboxes(config, gc, users)
        for mailbox in mailboxes:
            log.info("Reading the mailbox of %s", mailbox.dest_id)
            before = (result.duplicated, result.extra)
            try:
                folders = _dedupe_mailbox(gc, mailbox, delete, rows, result)
            except httpx.HTTPError as exc:
                # GraphClient has logged Graph's answer; this says whose mailbox.
                result.failed_accounts += 1
                log.error(
                    "The mailbox of %s could not be read to the end: %s",
                    mailbox.dest_id, str(exc).splitlines()[0],
                )
                continue
            finally:
                found = (result.duplicated - before[0], result.extra - before[1])
                if found[1]:
                    result.by_user[mailbox.dest_id] = found
            result.mailboxes += 1
            log.info(
                "%s: %d folder(s) read, %d message(s) there more than once, %d extra copy(ies)",
                mailbox.dest_id, folders, *found,
            )
    return result


def _dedupe_mailbox(
    gc: GraphClient, mailbox: Mailbox, delete: bool, rows: DetailWriter, result: DedupeResult
) -> int:
    """One mailbox, folder by folder; returns the number of folders read."""
    uid = mailbox.account_id
    skip = {
        folder_id
        for name in (DELETED_ITEMS, OUTBOX)
        if (folder_id := well_known_folder_id(gc, uid, name)) is not None
    }
    recorded: set[str] = set()
    with session_scope() as session:
        for name in mailbox.state_names:
            recorded |= migrated_dest_ids(session, name, "mail")
    folders = 0
    for folder_id, path in iter_mail_folders(gc, uid, skip):
        folders += 1
        listed = 0
        distinct: dict[str, dict[str, Any]] = {}
        for message in iter_folder_messages(gc, uid, folder_id):
            listed += 1
            distinct.setdefault(str(message["id"]), message)
        result.messages += len(distinct)
        log.debug("%s: %s: %d message(s) (%d listed)", mailbox.dest_id, path, len(distinct), listed)
        for group in duplicate_groups(distinct.values()):
            copies = _copies(gc, uid, group, recorded)
            if len(copies) < 2:  # the others were deleted while this ran
                continue
            keep, why = choose(copies)
            result.duplicated += 1
            _row(rows, mailbox, path, keep, KEEP, why)
            for copy in copies:
                if copy is keep:
                    continue
                result.extra += 1
                action, note = REMOVE, "would be moved to Deleted Items"
                if delete:
                    action, note = _move(gc, mailbox, copy)
                    if action == REMOVED:
                        result.removed += 1
                    elif action == GONE:
                        result.gone += 1
                    else:
                        result.failed += 1
                _row(rows, mailbox, path, copy, action, note)
    return folders


def _copies(
    gc: GraphClient, uid: str, group: list[dict[str, Any]], recorded: set[str]
) -> list[Copy]:
    """The copies of one message, each with what its attachments weigh. The
    attachments are only asked for when a copy says it has any: that is two
    requests for a duplicated message, none for the plain ones."""
    copies = [
        Copy(
            id=str(m["id"]),
            subject=str(m.get("subject") or ""),
            sent=str(m.get("sentDateTime") or ""),
            received=str(m.get("receivedDateTime") or ""),
            created=str(m.get("createdDateTime") or ""),
            internet_message_id=str(m.get("internetMessageId") or "").strip(),
            has_attachments=bool(m.get("hasAttachments")),
            recorded=str(m["id"]) in recorded,
        )
        for m in group
    ]
    if not any(c.has_attachments for c in copies):
        return copies
    present: list[Copy] = []
    for copy in copies:
        if copy.has_attachments:
            size = attachment_bytes(gc, uid, copy.id)
            if size is None:  # deleted since it was listed
                continue
            copy.attachment_bytes = size
        present.append(copy)
    return present


def _move(gc: GraphClient, mailbox: Mailbox, copy: Copy) -> tuple[str, str]:
    """Move one extra copy to Deleted Items; a refusal is that copy's outcome
    and the run goes on."""
    try:
        if move_to_deleted_items(gc, mailbox.account_id, copy.id):
            return REMOVED, "moved to Deleted Items"
        return GONE, "moved or deleted since it was listed"
    except httpx.HTTPError as exc:
        reason = str(exc).splitlines()[0]
        log.error(
            "Could not move a copy of '%s' in the mailbox of %s: %s",
            copy.subject, mailbox.dest_id, reason,
        )
        return FAILED, reason


def _row(
    rows: DetailWriter, mailbox: Mailbox, folder: str, copy: Copy, action: str, why: str
) -> None:
    rows.add(
        dest_user=mailbox.dest_id,
        folder=folder,
        action=action,
        why=why,
        subject=copy.subject,
        sent=copy.sent,
        received=copy.received,
        created=copy.created,
        attachment_bytes=copy.attachment_bytes,
        recorded="yes" if copy.recorded else "no",
        internet_message_id=copy.internet_message_id,
        message_id=copy.id,
    )
