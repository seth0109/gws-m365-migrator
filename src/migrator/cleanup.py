"""Find, and on request remove, the incomplete message copies earlier runs left
in destination mailboxes (`migrator cleanup-incomplete`).

Until a failed attachment made the importer take back the message it had just
created (see `microsoft/mail.py:_attach_all`), an import that failed while
adding attachments left that message where it was: the body and whatever had
been attached so far. The state database never held its id, only that the item
failed. The log does hold it, because the job logged the failed request:

    Failed message <source id>: Client error '405 Method Not Allowed' for url
    '<graph root>/users/<account id>/messages/<message id>/attachments/createUploadSession'

A failed import whose error names a message's attachments is, exactly, an
import that had created that message. Those lines are the whole input: no
mailbox is searched and nothing is guessed from what a message looks like.

A copy is only taken out when all of this holds:

- there is still a message at that id. A copy its owner filed elsewhere has a
  new id and is not followed; one already in Deleted Items is left there;
- the state database has the source message as `done`, so the mailbox holds a
  complete copy. Until then the incomplete one is the best there is, and it
  stays;
- it is not the copy the state database records for that message.

"Taken out" is a move to the mailbox's Deleted Items, and only with
`delete=True`; without it the same list is produced and nothing is changed.
Only the destination tenant is contacted.

Not covered: an import that failed on a timeout (the error names no URL), and
the extra folder copies of `multi_label_policy: duplicate`, whose failures are
warnings. `migrator dedupe` finds those next to the complete copy.
"""
from __future__ import annotations

import logging
import re
from collections import Counter
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote

import httpx

from .config import Config, UserMapping
from .listing import DetailWriter
from .microsoft.graph_client import GraphClient
from .microsoft.mailbox import (
    DELETED_ITEMS,
    Mailbox,
    folder_display_name,
    get_message,
    move_to_deleted_items,
    resolve_mailboxes,
    well_known_folder_id,
)
from .state.db import ItemState, get_item_state, session_scope

log = logging.getLogger(__name__)

REMOVE = "remove"  # without delete=True: would be moved to Deleted Items
REMOVED = "removed"  # moved to Deleted Items
GONE = "gone"  # no message at that id any more
IN_DELETED_ITEMS = "in deleted items"  # already there; left
NO_COMPLETE_COPY = "kept: no complete copy yet"
NOT_IN_STATE = "kept: not in the state database"
RECORDED = "kept: recorded as the migrated copy"
FAILED = "failed"  # the move was refused

CSV_COLUMNS = [
    "dest_user",
    "action",
    "subject",
    "received",
    "folder",
    "has_attachments",
    "note",
    "source_message_id",
    "message_id",
]

# `mail_job`'s line for an import that raised, when what it raised is httpx's
# error for a refused request ("Client error '405 Method Not Allowed' for url '...'").
_FAILED_IMPORT = re.compile(
    r"Failed message (?P<source>.+?): [A-Za-z ]+ '\d{3}[^']*' for url '(?P<url>[^']+)'"
)
# The two requests that add an attachment to a message that already exists.
_ATTACHMENTS = re.compile(
    r"^/users/(?P<account>[^/]+)/messages/(?P<message>[^/]+)"
    r"/attachments(?:/createUploadSession)?/?$"
)


@dataclass(frozen=True)
class LoggedFailure:
    """One import the log shows failing after it had created its message."""

    source_id: str  # the source message being imported
    account_id: str  # the destination account, as the request addressed it
    message_id: str  # the message that import created


@dataclass
class CleanupResult:
    """What `cleanup_incomplete` found and did, for the CLI to report."""

    logged: int = 0  # incomplete copies the log names on this destination
    other_accounts: int = 0  # of those, in accounts this run was not asked about
    other_services: int = 0  # failed imports logged against another Graph service
    mailboxes: int = 0  # accounts looked at
    failed_accounts: int = 0  # mappings whose destination account did not resolve
    outcomes: Counter[str] = field(default_factory=Counter)


def read_failures(logs: Iterable[Path], graph_root: str) -> tuple[list[LoggedFailure], int]:
    """The imports `logs` show failing on a request to a message's attachments
    under `graph_root`, each message once, in the order logged; and how many
    such lines name another service root (a log of another cloud or setup)."""
    root = graph_root.rstrip("/")
    found: dict[tuple[str, str], LoggedFailure] = {}
    elsewhere = 0
    for path in logs:
        # The log is written as UTF-8; a byte that is not must not stop the read.
        with open(path, encoding="utf-8", errors="replace") as fh:
            for line in fh:
                if "Failed message " not in line:
                    continue
                failed = _FAILED_IMPORT.search(line)
                if failed is None:
                    continue
                url = failed["url"].split("?", 1)[0]
                if not url.startswith(f"{root}/"):
                    if "/attachments" in url:
                        elsewhere += 1
                    continue
                target = _ATTACHMENTS.match(url[len(root):])
                if target is None:
                    continue
                failure = LoggedFailure(
                    failed["source"], unquote(target["account"]), unquote(target["message"])
                )
                found.setdefault((failure.account_id.lower(), failure.message_id), failure)
    return list(found.values()), elsewhere


def cleanup_incomplete(
    config: Config,
    gc: GraphClient,
    logs: Sequence[Path],
    users: list[UserMapping] | None = None,
    *,
    delete: bool = False,
    detail: Path | None = None,
) -> CleanupResult:
    """List the incomplete copies `logs` name in the mailboxes of `users` (all
    mappings when None), with what applies to each, and with `delete` move the
    removable ones to Deleted Items. `detail` is the CSV the list is written to."""
    failures, elsewhere = read_failures(logs, gc.base_url)
    result = CleanupResult(logged=len(failures), other_services=elsewhere)
    with DetailWriter(detail, CSV_COLUMNS) as rows:
        if not failures:
            return result
        mailboxes, result.failed_accounts = resolve_mailboxes(config, gc, users)
        result.mailboxes = len(mailboxes)
        by_account = {m.account_id.lower(): m for m in mailboxes}
        deleted_items: dict[str, str | None] = {}
        folder_names: dict[tuple[str, str], str] = {}
        for failure in failures:
            mailbox = by_account.get(failure.account_id.lower())
            if mailbox is None:
                result.other_accounts += 1
                continue
            uid = mailbox.account_id
            try:
                message = get_message(gc, uid, failure.message_id)
                if message is None:
                    outcome, note = GONE, "moved or deleted since"
                else:
                    if uid not in deleted_items:
                        deleted_items[uid] = well_known_folder_id(gc, uid, DELETED_ITEMS)
                    outcome, note = _decide(mailbox, failure, message, deleted_items[uid])
                    if outcome == REMOVE and delete:
                        moved = move_to_deleted_items(gc, uid, failure.message_id)
                        outcome = REMOVED if moved else GONE
                        note = "moved to Deleted Items" if moved else "moved or deleted since"
            except httpx.HTTPError as exc:
                # GraphClient has logged Graph's answer; this says which copy.
                outcome, note = FAILED, str(exc).splitlines()[0]
                message = None
                log.error(
                    "Could not check or move the copy %s in the mailbox of %s: %s",
                    failure.message_id, mailbox.dest_id, note,
                )
            result.outcomes[outcome] += 1
            folder = ""
            if message is not None and (folder_id := message.get("parentFolderId")):
                key = (uid, str(folder_id))
                if key not in folder_names:
                    folder_names[key] = _folder_name(gc, uid, str(folder_id))
                folder = folder_names[key]
            rows.add(
                dest_user=mailbox.dest_id,
                action=outcome,
                subject=(message or {}).get("subject", ""),
                received=(message or {}).get("receivedDateTime", ""),
                folder=folder,
                has_attachments=_yes_no((message or {}).get("hasAttachments")),
                note=note,
                source_message_id=failure.source_id,
                message_id=failure.message_id,
            )
    return result


def _decide(
    mailbox: Mailbox, failure: LoggedFailure, message: dict[str, object], deleted_items: str | None
) -> tuple[str, str]:
    """(outcome, note) for a copy that is still in the mailbox."""
    if deleted_items is not None and message.get("parentFolderId") == deleted_items:
        return IN_DELETED_ITEMS, "left where it is"
    state = _source_state(mailbox, failure.source_id)
    if state is None:
        return NOT_IN_STATE, (
            "the state database has no record of its source message, so nothing says a "
            "complete copy exists"
        )
    if state.status != "done":
        return NO_COMPLETE_COPY, (
            f"its source message is '{state.status}' in the state database: run a pass "
            "that migrates it, then this command again"
        )
    if state.dest_id == failure.message_id:
        return RECORDED, "the state database records this message as the migrated copy"
    return REMOVE, "a complete copy was migrated since"


def _source_state(mailbox: Mailbox, source_id: str) -> ItemState | None:
    """State of the source message a logged failure was importing, under any
    of the names this account is migrated from."""
    with session_scope() as session:
        for name in mailbox.state_names:
            state = get_item_state(session, name, "mail", source_id)
            if state is not None:
                return state
    return None


def _folder_name(gc: GraphClient, uid: str, folder_id: str) -> str:
    """Best effort: the list is still useful without the folder column."""
    try:
        return folder_display_name(gc, uid, folder_id)
    except httpx.HTTPError:
        return ""


def _yes_no(value: object) -> str:
    return "" if value is None else ("yes" if value else "no")
