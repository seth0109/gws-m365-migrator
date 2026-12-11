"""What the mailbox housekeeping commands (`cleanup-incomplete`, `dedupe`)
ask of a destination mailbox: which accounts, which folders, which messages,
and the one change they make.

Nothing here deletes. A message is taken out of its folder by moving it to the
mailbox's Deleted Items, where its owner still has it and can put it back; a
Graph DELETE is not documented to leave it anywhere the owner can reach.
"""
from __future__ import annotations

import logging
from collections.abc import Collection, Iterator
from dataclasses import dataclass, field
from typing import Any

import httpx

from ..config import Config, UserMapping
from .accounts import AccountNotReady, resolve_account
from .graph_client import GraphClient

log = logging.getLogger(__name__)

DELETED_ITEMS = "deleteditems"
OUTBOX = "outbox"

# Graph's default page is 10 messages; the documented range of $top is 1-1000.
_MESSAGE_PAGE = 500
# Graph returns 10 folders to a page unless asked for more.
_FOLDER_PAGE = 100
# Every name here is a property of the v1.0 `message` resource. Only what is
# compared or shown is asked for: a full message is its whole body.
LISTED_PROPERTIES = (
    "id,internetMessageId,subject,sentDateTime,receivedDateTime,createdDateTime,hasAttachments"
)


@dataclass
class Mailbox:
    """One destination account, and the mappings that migrate into it."""

    account_id: str  # directory object id: what the mail job addresses it by
    dest_id: str  # as the config names it, for output
    # `source_id` of every mapping into this account: the names its state is
    # filed under (two source mailboxes may be migrated into one account).
    state_names: list[str] = field(default_factory=list)


def resolve_mailboxes(
    config: Config, gc: GraphClient, users: list[UserMapping] | None
) -> tuple[list[Mailbox], int]:
    """The destination account of each mapping, once each, and how many
    mappings did not resolve (each logged as one line). Shared mailboxes are
    accounts like any other here: they hold mail."""
    found: dict[str, Mailbox] = {}
    failed = 0
    remedies: dict[str, int] = {}
    targets = config.users if users is None else users
    for user in targets:
        try:
            account = resolve_account(
                gc, user.dest_id, "dest_id", config.destination, sample_names=False
            )
        except AccountNotReady as exc:
            failed += 1
            remedies[exc.remedy] = remedies.get(exc.remedy, 0) + 1
            log.error("Not checked: %s: %s", exc.side, exc.brief)
            continue
        account_id = str(account["id"])
        mailbox = found.setdefault(account_id.lower(), Mailbox(account_id, user.dest_id))
        mailbox.state_names.append(user.source_id)
    for remedy, count in remedies.items():
        log.error("%d of %d account(s) not found. %s", count, len(targets), remedy)
    return list(found.values()), failed


def well_known_folder_id(gc: GraphClient, user_id: str, name: str) -> str | None:
    """Id of the folder a well-known name (`deleteditems`, `outbox`, ...)
    stands for in this mailbox; None when the mailbox has no such folder."""
    try:
        folder = gc.get(
            f"/users/{user_id}/mailFolders/{name}",
            params={"$select": "id"},
            user_key=user_id,
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return None
        raise
    return str(folder["id"])


def folder_display_name(gc: GraphClient, user_id: str, folder_id: str) -> str:
    """What the mailbox calls a folder; "" when it is gone."""
    try:
        folder = gc.get(
            f"/users/{user_id}/mailFolders/{folder_id}",
            params={"$select": "displayName"},
            user_key=user_id,
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return ""
        raise
    return str(folder.get("displayName") or "")


def iter_mail_folders(
    gc: GraphClient, user_id: str, skip: Collection[str] = ()
) -> Iterator[tuple[str, str]]:
    """(folder id, path) of every mail folder of the mailbox, sub-folders
    included. A folder whose id is in `skip` is left out with everything under
    it. Hidden folders are not listed (Graph leaves them out unless asked)."""

    def walk(parent: str, container: str) -> Iterator[tuple[str, str]]:
        for page in gc.paginate(
            f"/users/{user_id}/{container}",
            user_key=user_id,
            params={"$top": str(_FOLDER_PAGE), "$select": "id,displayName"},
        ):
            for folder in page:
                folder_id = str(folder["id"])
                if folder_id in skip:
                    continue
                name = str(folder.get("displayName") or folder_id)
                path = f"{parent}\\{name}" if parent else name
                yield folder_id, path
                yield from walk(path, f"mailFolders/{folder_id}/childFolders")

    yield from walk("", "mailFolders")


def iter_folder_messages(
    gc: GraphClient, user_id: str, folder_id: str
) -> Iterator[dict[str, Any]]:
    """The messages directly in one folder, `LISTED_PROPERTIES` of each.

    The listing is paged by position while the mailbox stays in use, so a
    message can come back on two pages: callers must tell messages apart by
    `id`, never by how often they were listed."""
    for page in gc.paginate(
        f"/users/{user_id}/mailFolders/{folder_id}/messages",
        user_key=user_id,
        params={"$top": str(_MESSAGE_PAGE), "$select": LISTED_PROPERTIES},
    ):
        yield from page


def get_message(gc: GraphClient, user_id: str, message_id: str) -> dict[str, Any] | None:
    """A message by id, or None when there is none at that id: deleted, or
    moved to another folder (which gives it a new id)."""
    try:
        message: dict[str, Any] = gc.get(
            f"/users/{user_id}/messages/{message_id}",
            params={"$select": "id,subject,receivedDateTime,hasAttachments,parentFolderId"},
            user_key=user_id,
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return None
        raise
    return message


def attachment_bytes(gc: GraphClient, user_id: str, message_id: str) -> int | None:
    """Total size of a message's attachments; None when the message is gone.

    `$select` is not an optimisation here: without it the listing carries
    `contentBytes`, the content of every file attachment."""
    total = 0
    try:
        for page in gc.paginate(
            f"/users/{user_id}/messages/{message_id}/attachments",
            user_key=user_id,
            params={"$select": "id,size"},
            quiet_statuses=(404,),
        ):
            total += sum(int(a.get("size") or 0) for a in page)
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return None
        raise
    return total


def move_to_deleted_items(gc: GraphClient, user_id: str, message_id: str) -> bool:
    """Move a message to the mailbox's Deleted Items. False when there is no
    message at that id any more, which leaves nothing to do."""
    try:
        gc.post(
            f"/users/{user_id}/messages/{message_id}/move",
            user_key=user_id,
            json={"destinationId": DELETED_ITEMS},
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return False
        raise
    return True
