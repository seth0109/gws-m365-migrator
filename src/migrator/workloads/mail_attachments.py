"""Where the attachments a mailbox cannot take are put instead: its owner's
OneDrive (`workloads.mail.oversize_attachments: onedrive`).

Graph cannot add an attachment over 3 MB to a message in the US Government
clouds (see `microsoft/mail.py`), but it can upload a file of any size to a
drive there. So the message is migrated with a note in the attachment's place,
as under `placeholder`, and the file itself goes to

    Migrated mail attachments/<year>/<day received> <subject>/<file name>

in the OneDrive of the account the mailbox belongs to. Nothing links the two:
the note names the folder, and the folder is named after the message.

Rules the rest relies on:

- **A message has a folder of its own**, created new (OneDrive picks a free
  name when two messages share a day and a subject) and recorded in
  `FolderMap` under the message's source id. Every later write for that
  message — a retried import, a catch-up for a message migrated earlier — goes
  to the recorded folder and replaces by name, so nothing is ever uploaded
  next to itself and one message never overwrites another's file.
- **Saving never fails an import.** `MessageAttachments.save` is the `keep`
  hook of `mail.import_message`: it returns the folder, or None, and logs why.
  A message whose attachment could not be saved is migrated with the plain
  note and recorded as missing it; `mail_job` saves it on a later pass.
- **The OneDrive is looked for once per user and run**, when the first
  attachment needs it: requested if it does not exist (`ensure_onedrive`,
  which can wait a few minutes) and given up for this run if it is still not
  there. A shared mailbox has none and is never asked.
"""
from __future__ import annotations

import hashlib
import logging
from collections.abc import Callable

import httpx

from ..config import Microsoft365DestinationConfig, UserMapping
from ..microsoft.accounts import AccountNotReady
from ..microsoft.files import (
    create_folder,
    ensure_folder,
    ensure_onedrive,
    upload_large_file,
    upload_small_file,
)
from ..microsoft.graph_client import GraphClient
from ..state.db import get_folder, session_scope, upsert_folder
from ..transform.paths import sanitize_segment

log = logging.getLogger(__name__)

ROOT_FOLDER = "Migrated mail attachments"
# FolderMap namespace: source message id -> the folder kept for that message.
FOLDER_WORKLOAD = "mail_attachments"
# Same split as the files workload: one PUT up to here, an upload session above.
_SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024
_SUBJECT_MAX = 80
_NO_YEAR = "Undated"

# (subject, day received as YYYY-MM-DD), read only when a folder has to be named.
Label = Callable[[], tuple[str, str]]


class AttachmentStore:
    """The OneDrive of one destination account, as a place for attachments."""

    def __init__(
        self,
        gc: GraphClient,
        tenant: Microsoft365DestinationConfig,
        user: UserMapping,
        ms_user_id: str,
        sign_in_name: str,
    ) -> None:
        self._gc = gc
        self._tenant = tenant
        self._user = user
        self._uid = ms_user_id
        self._sign_in_name = sign_in_name
        self._drive_root = f"users/{ms_user_id}/drive"
        self._ready: bool | None = None  # None: not looked at yet
        self._root_id = ""
        self._years: dict[str, str] = {}
        self.saved = 0  # attachments put in the OneDrive by this run

    def available(self) -> bool:
        """Whether attachments can be saved in this run. The first call finds
        out (and says why not, once); it is only made when there is something
        to save."""
        if self._ready is None:
            self._ready = False  # asked once a run, however the asking ends
            self._ready = self._open()
        return self._ready

    def _open(self) -> bool:
        later = "They stay notes in the messages for now; a later pass saves them."
        if self._user.mailbox_type == "shared":
            log.warning(
                "%s is a shared mailbox and has no OneDrive: its attachments over 3 MB are "
                "not saved anywhere and stay notes in the messages.",
                self._user.dest_id,
            )
            return False
        try:
            ensure_onedrive(self._gc, self._uid, self._sign_in_name, self._tenant)
            self._root_id = ensure_folder(
                self._gc, self._drive_root, self._uid, None, ROOT_FOLDER
            )
        except AccountNotReady as exc:
            log.warning(
                "Attachments over 3 MB of %s are not saved to OneDrive in this run: %s %s "
                "`migrator provision-onedrive` creates the missing OneDrives and says what "
                "is in the way.",
                self._user.dest_id, exc.brief, later,
            )
            return False
        except Exception as exc:  # noqa: BLE001 - the mail is migrated either way
            # GraphClient has logged Graph's answer (a 403 is the app lacking the
            # files permissions); this says what it means for the mail.
            log.warning(
                "Attachments over 3 MB of %s are not saved to OneDrive in this run: its "
                "OneDrive could not be opened (%s). %s",
                self._user.dest_id, str(exc).splitlines()[0], later,
            )
            return False
        return True

    def for_message(self, source_id: str, label: Label) -> MessageAttachments:
        return MessageAttachments(self, source_id, label)

    # -- used by MessageAttachments ----------------------------------------- #
    def _recorded_folder(self, source_id: str) -> tuple[str, str] | None:
        with session_scope() as session:
            return get_folder(session, self._user.source_id, FOLDER_WORKLOAD, source_id)

    def _new_folder(self, source_id: str, label: Label) -> tuple[str, str]:
        """Create and record the folder of one message; (id, path)."""
        subject, day = label()
        year = day[:4] if len(day) >= 4 and day[:4].isdigit() else _NO_YEAR
        if year not in self._years:
            self._years[year] = ensure_folder(
                self._gc, self._drive_root, self._uid, self._root_id, year
            )
        subject = " ".join(subject.split())[:_SUBJECT_MAX].strip() or "(no subject)"
        wanted = sanitize_segment(f"{day} {subject}".strip())
        folder_id, name = create_folder(
            self._gc, self._drive_root, self._uid, self._years[year], wanted
        )
        path = f"{ROOT_FOLDER}/{year}/{name}"
        with session_scope() as session:
            upsert_folder(
                session, self._user.source_id, FOLDER_WORKLOAD, source_id, folder_id, path
            )
        return folder_id, path

    def _upload(self, folder_id: str, file_name: str, data: bytes) -> None:
        if len(data) <= _SIMPLE_UPLOAD_MAX:
            # A PUT to a name replaces what is there (Graph's default for PUT).
            upload_small_file(self._gc, self._drive_root, self._uid, folder_id, file_name, data)
        else:
            upload_large_file(
                self._gc, self._drive_root, self._uid, folder_id, file_name, data,
                conflict="replace",
            )


class MessageAttachments:
    """The attachments of one message in its owner's OneDrive. `save` is what
    `mail.import_message` takes as `keep`."""

    def __init__(self, store: AttachmentStore, source_id: str, label: Label) -> None:
        self._store = store
        self._source_id = source_id
        self._label = label
        self._folder: tuple[str, str] | None = None  # (id, path)
        self._recorded = False  # the folder is one an earlier run created
        self._names: set[str] = set()  # file names given out, casefolded
        self._kept: dict[tuple[str, str], str] = {}  # (name, content hash) -> folder path

    def save(self, name: str, content_type: str, data: bytes) -> str | None:
        """Put one attachment in the message's folder and return the folder's
        path; None when it could not be saved (logged here, never raised)."""
        store = self._store
        if not store.available():
            return None
        # The same attachment again within one run (a copy of the message in a
        # second folder): it is there already.
        key = (name, hashlib.sha256(data).hexdigest())
        if key in self._kept:
            return self._kept[key]
        try:
            path = self._write(self._free_name(name), data)
        except httpx.HTTPError as exc:
            log.warning(
                "Attachment %r of message %s could not be saved to the OneDrive of %s: %s",
                name, self._source_id, store._user.dest_id, str(exc).splitlines()[0],
            )
            return None
        self._kept[key] = path
        store.saved += 1
        return path

    def _write(self, file_name: str, data: bytes) -> str:
        store = self._store
        if self._folder is None:
            recorded = store._recorded_folder(self._source_id)
            self._recorded = recorded is not None
            self._folder = recorded or store._new_folder(self._source_id, self._label)
        try:
            store._upload(self._folder[0], file_name, data)
        except httpx.HTTPStatusError as exc:
            if exc.response.status_code != 404 or not self._recorded:
                raise
            # The folder an earlier run recorded is gone (its owner deleted
            # it): this message gets a new one.
            self._recorded = False
            self._folder = store._new_folder(self._source_id, self._label)
            store._upload(self._folder[0], file_name, data)
        return self._folder[1]

    def _free_name(self, name: str) -> str:
        """A file name for the folder that no other attachment of this message
        has: two parts called `image.png` become `image.png`, `image (2).png`.
        The order of a message's attachments does not change, so a later run
        gives each the name it had."""
        clean = sanitize_segment(name or "attachment")
        stem, dot, extension = clean.rpartition(".")
        if not dot or not stem:
            stem, extension = clean, ""
        candidate, n = clean, 1
        while candidate.casefold() in self._names:
            n += 1
            candidate = f"{stem} ({n}).{extension}" if extension else f"{stem} ({n})"
        self._names.add(candidate.casefold())
        return candidate
