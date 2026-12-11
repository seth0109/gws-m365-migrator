"""`workloads.mail.oversize_attachments: onedrive`: an attachment a mailbox in
GCC High / DoD cannot take is saved to its owner's OneDrive.

`run_mail` runs against a model of one destination account, its mailbox and
its OneDrive, behind a real `GraphClient`, so every request is checked: the
mailbox refuses an attachment over 3 MB however it is offered, an upload URL
must arrive without the token, and a folder or file that is written twice
shows up as such.

Covered: where a file lands and what the message and the state row say about
it; one folder per message, also for two messages that look alike and for a
retried import; the drive being asked nothing until it is needed, and once;
the accounts that have no OneDrive; an upload that is refused; and the
catch-up for messages an earlier pass migrated with only a note.
"""
from __future__ import annotations

import base64
import functools
import json
import re
from collections.abc import Iterator
from email.message import EmailMessage
from pathlib import Path
from typing import Any
from urllib.parse import unquote

import httpx
import pytest
from sqlalchemy import select

from migrator.config import Config, UserMapping
from migrator.connectors.base import BaseSource, SourceMessage, mail_state_hash
from migrator.context import JobContext
from migrator.microsoft import files
from migrator.microsoft.files import upload_large_file
from migrator.microsoft.graph_client import GraphClient
from migrator.microsoft.mail import message_label
from migrator.state.db import (
    count_items_kept_elsewhere,
    count_items_left_incomplete,
    get_cursor,
    get_folder,
    init_db,
    session_scope,
    upsert_folder,
)
from migrator.state.models import FolderMap, ItemMap
from migrator.workloads.mail_attachments import FOLDER_WORKLOAD, ROOT_FOLDER, AttachmentStore
from migrator.workloads.mail_job import run_mail

HOST = "graph.microsoft.us"
UPLOADS = "dst.sharepoint.us"  # where upload sessions take their bytes
SRC, ADAM, OID = "adam@src.example", "adam@dst.example", "oid-adam"
_3MB = 3 * 1024 * 1024
_4MB = 4 * 1024 * 1024
BIG = b"P" * (_3MB + 1)  # just over what the mailbox takes
FOLDER = f"{ROOT_FOLDER}/2025/2025-12-09 Site drawings"
LEFT_OUT = "attachment(s) over 3 MB left out: plan.pdf (3.0 MB) | subject: Site drawings"
SAVED = (
    f"attachment(s) over 3 MB saved to OneDrive folder '{FOLDER}': plan.pdf (3.0 MB) "
    "| subject: Site drawings"
)


class _Tokens:
    def __init__(self, host: str) -> None:
        self.graph_base = f"https://{host}/v1.0"

    def get_token(self, scope: str | None = None) -> str:
        return "tok"


def _error(status: int, code: str, message: str = "") -> httpx.Response:
    return httpx.Response(status, json={"error": {"code": code, "message": message or code}})


class _Account:
    """One destination account: a mailbox that takes no attachment over 3 MB,
    and a OneDrive."""

    def __init__(self, host: str = HOST) -> None:
        self.host = host
        self.has_drive = True
        self.items: dict[str, dict[str, Any]] = {}  # drive item id -> name, parent, data
        self.mail: dict[str, dict[str, Any]] = {}  # message id -> folder, attachments
        self.removed_mail: list[str] = []
        self.patched: list[tuple[str, dict[str, Any]]] = []
        self.sessions: dict[str, dict[str, Any]] = {}
        self.written: list[str] = []  # file names, in the order they were stored
        self.refuse_uploads: set[str] = set()  # file names the drive answers 403 for
        self.refuse_creates = 0  # message creates to answer 403 before taking one
        self.requests: list[httpx.Request] = []
        self._ids = 0

    # -- what the tests read ------------------------------------------------ #
    def _path(self, item_id: str | None) -> str:
        names: list[str] = []
        while item_id is not None:
            names.append(self.items[item_id]["name"])
            item_id = self.items[item_id]["parent"]
        return "/".join(reversed(names))

    def stored(self) -> dict[str, bytes]:
        """Every file in the drive: path -> content."""
        return {
            self._path(i): item["data"]
            for i, item in self.items.items() if item["data"] is not None
        }

    def folders(self) -> list[str]:
        return sorted(self._path(i) for i, item in self.items.items() if item["data"] is None)

    def attachments(self, message_id: str = "msg-1") -> dict[str, bytes]:
        return dict(self.mail[message_id]["attachments"])

    def asked(self, fragment: str, method: str | None = None) -> list[httpx.Request]:
        return [
            r for r in self.requests
            if fragment in r.url.path and method in (None, r.method)
        ]

    def mailbox_writes(self) -> list[str]:
        return [
            f"{r.method} {r.url.path}" for r in self.requests
            if r.method != "GET" and r.url.host == self.host and "/drive" not in r.url.path
        ]

    def forget(self) -> None:
        """Start counting requests afresh (before a second pass)."""
        self.requests.clear()
        self.written.clear()

    # -- answering ---------------------------------------------------------- #
    def _id(self, kind: str) -> str:
        self._ids += 1
        return f"{kind}-{self._ids}" if kind != "msg" else f"msg-{len(self.mail) + 1}"

    def __call__(self, req: httpx.Request) -> httpx.Response:
        self.requests.append(req)
        if req.url.host == UPLOADS:
            assert "Authorization" not in req.headers, "the token went to an upload URL"
            return self._chunk(req)
        assert req.url.host == self.host, f"request left the destination cloud: {req.url}"
        assert req.headers["Authorization"] == "Bearer tok"
        raw = req.url.raw_path.decode().split("?")[0]
        parts = raw.removeprefix("/v1.0/").split("/")
        if parts[0] == "sites":  # where a missing OneDrive is requested: not granted here
            return _error(403, "accessDenied")
        assert parts[0] == "users" and unquote(parts[1]) in (ADAM, OID), req.url
        if len(parts) == 2:
            assert req.method == "GET"
            return httpx.Response(200, json={"id": OID, "userPrincipalName": ADAM})
        assert parts[1] == OID, f"not addressed by object id: {req.url}"
        if parts[2] == "drive":
            return self._drive(req, parts[3:])
        return self._mailbox(req, parts[2:])

    def _mailbox(self, req: httpx.Request, rest: list[str]) -> httpx.Response:
        if rest == ["mailFolders"]:
            if req.method == "GET":
                return httpx.Response(200, json={"value": []})
            name = json.loads(req.content)["displayName"]
            return httpx.Response(201, json={"id": f"F-{name}", "displayName": name})
        if rest[0] == "mailFolders":
            assert req.method == "POST" and rest[2:] == ["messages"], req.url
            if self.refuse_creates:
                self.refuse_creates -= 1
                return _error(403, "ErrorAccessDenied")
            assert len(req.content) < _4MB, "Graph takes 4 MB in one request"
            message_id = self._id("msg")
            self.mail[message_id] = {"folder": rest[1], "attachments": {}}
            if not req.headers["Content-Type"].startswith("text/plain"):  # not raw MIME
                for attachment in json.loads(req.content).get("attachments", []):
                    self._attach(message_id, attachment)
            return httpx.Response(201, json={"id": message_id})
        assert rest[0] == "messages" and rest[1] in self.mail, req.url
        message_id = rest[1]
        if req.method == "DELETE":
            assert len(rest) == 2
            self.removed_mail.append(message_id)
            return httpx.Response(204)
        if req.method == "PATCH":
            assert len(rest) == 2
            self.patched.append((message_id, json.loads(req.content)))
            return httpx.Response(200, json={"id": message_id})
        assert req.method == "POST" and rest[2] == "attachments", req.url
        if rest[3:] == ["createUploadSession"]:
            return _error(405, "ErrorInvalidRequest", "The OData request is not supported.")
        assert len(rest) == 3
        self._attach(message_id, json.loads(req.content))
        return httpx.Response(201, json={"id": self._id("att")})

    def _attach(self, message_id: str, attachment: dict[str, Any]) -> None:
        data = base64.b64decode(attachment["contentBytes"])
        assert len(data) <= _3MB, f"{attachment['name']}: more than the mailbox takes"
        self.mail[message_id]["attachments"][attachment["name"]] = data

    def _drive(self, req: httpx.Request, rest: list[str]) -> httpx.Response:
        if not self.has_drive:
            return _error(404, "ResourceNotFound", "User's mysite not found.")
        if not rest:
            assert req.method == "GET"
            return httpx.Response(200, json={"id": "drive-1"})
        if rest == ["root", "children"]:
            return self._children(req, None)
        assert rest[0] == "items", req.url
        if rest[1].endswith(":"):  # items/{folder}:/{file name}:/content
            assert rest[2].endswith(":") and len(rest) == 4, req.url
            parent, name = rest[1][:-1], unquote(rest[2][:-1])
            if parent not in self.items:
                return _error(404, "itemNotFound")
            if name in self.refuse_uploads:
                return _error(403, "accessDenied")
            if rest[3] == "content":
                assert req.method == "PUT"
                assert len(req.content) <= _4MB, "too large for one PUT in this tool"
                return self._file(parent, name, req.content, "replace")
            assert rest[3] == "createUploadSession" and req.method == "POST", req.url
            conflict = json.loads(req.content)["item"]["@microsoft.graph.conflictBehavior"]
            session = self._id("up")
            self.sessions[session] = {
                "parent": parent, "name": name, "conflict": conflict, "data": b"", "chunks": 0,
            }
            return httpx.Response(200, json={"uploadUrl": f"https://{UPLOADS}/up/{session}"})
        assert rest[2:] == ["children"], req.url
        if rest[1] not in self.items:
            return _error(404, "itemNotFound")
        return self._children(req, rest[1])

    def _children(self, req: httpx.Request, parent: str | None) -> httpx.Response:
        mine = [(i, item) for i, item in self.items.items() if item["parent"] == parent]
        if req.method == "GET":
            assert req.url.params["$select"] == "id,name,folder"
            return httpx.Response(200, json={"value": [
                {"id": i, "name": item["name"], **({"folder": {}} if item["data"] is None else {})}
                for i, item in mine
            ]})
        assert req.method == "POST", req.url
        body = json.loads(req.content)
        assert body["folder"] == {}
        name = body["name"]
        assert name == name.strip() and not re.search(r'[~#%&*{}\\:<>?/|"]', name), name
        taken = {item["name"].casefold() for _, item in mine}
        if name.casefold() in taken:
            if body["@microsoft.graph.conflictBehavior"] == "fail":
                return _error(409, "nameAlreadyExists")
            assert body["@microsoft.graph.conflictBehavior"] == "rename"
            n = 1
            while f"{name} {n}".casefold() in taken:
                n += 1
            name = f"{name} {n}"
        item_id = self._id("item")
        self.items[item_id] = {"name": name, "parent": parent, "data": None}
        return httpx.Response(201, json={"id": item_id, "name": name, "folder": {}})

    def _file(self, parent: str, name: str, data: bytes, conflict: str) -> httpx.Response:
        self.written.append(name)
        for item_id, item in self.items.items():
            if item["parent"] == parent and item["name"].casefold() == name.casefold():
                assert conflict == "replace", f"a second {name} next to the first"
                item["data"] = data
                return httpx.Response(200, json={"id": item_id, "name": name, "size": len(data)})
        item_id = self._id("item")
        self.items[item_id] = {"name": name, "parent": parent, "data": data}
        return httpx.Response(201, json={"id": item_id, "name": name, "size": len(data)})

    def _chunk(self, req: httpx.Request) -> httpx.Response:
        session = self.sessions[req.url.path.rsplit("/", 1)[1]]
        assert req.method == "PUT"
        sent = re.fullmatch(r"bytes (\d+)-(\d+)/(\d+)", req.headers["Content-Range"])
        assert sent is not None
        first, last, total = (int(n) for n in sent.groups())
        assert first == len(session["data"]) and last - first + 1 == len(req.content)
        session["data"] += req.content
        session["chunks"] += 1
        if last + 1 < total:
            return httpx.Response(202, json={"nextExpectedRanges": [f"{last + 1}-"]})
        return self._file(session["parent"], session["name"], session["data"], session["conflict"])


class _Source(BaseSource):
    capabilities = {"mail"}

    def __init__(self, messages: list[SourceMessage]) -> None:
        super().__init__()
        self.messages = messages

    def iter_messages(self, user: UserMapping, since: str | None) -> Iterator[SourceMessage]:
        self._set_cursor("mail", "cursor-2")
        yield from self.messages


@functools.cache  # the same few messages are built again for every pass
def _raw(
    source_id: str,
    *attached: tuple[str, bytes],
    subject: str | None = "Site drawings",
    date: str | None = "Tue, 09 Dec 2025 13:42:55 +0000",
) -> bytes:
    m = EmailMessage()
    if subject is not None:
        m["Subject"] = subject
    m["From"] = "x@src.example"
    m["To"] = SRC
    if date is not None:
        m["Date"] = date
    m["Message-ID"] = f"<{source_id}@src.example>"
    m.set_content("see attached")
    for name, data in attached:
        m.add_attachment(data, maintype="application", subtype="pdf", filename=name)
    return m.as_bytes()


def _message(
    source_id: str,
    *attached: tuple[str, bytes],
    subject: str | None = "Site drawings",
    unread: bool = False,
    folders: tuple[str, ...] = ("Inbox",),
) -> SourceMessage:
    return SourceMessage(
        source_id=source_id, raw_mime=_raw(source_id, *attached, subject=subject),
        folder_paths=list(folders), subject=subject or "", is_read=not unread,
        state_hash=mail_state_hash(not unread, False, []),
    )


def _config(
    oversize: str = "onedrive",
    import_mode: str = "json",
    shared: bool = False,
    cloud: str = "gcc_high",
) -> Config:
    user = {"source_id": SRC, "dest_id": ADAM}
    return Config.model_validate({
        "source": {
            "type": "google_workspace",
            "service_account_key_file": "k.json",
            "admin_email": "admin@src.example",
        },
        "destination": {
            "type": "microsoft365", "tenant_id": "t", "client_id": "c", "client_secret": "s",
            "cloud": cloud,
        },
        "users": [user | {"mailbox_type": "shared"} if shared else user],
        "workloads": {"mail": {"import_mode": import_mode, "oversize_attachments": oversize}},
    })


def _gc(account: _Account) -> GraphClient:
    gc = GraphClient(token_provider=_Tokens(account.host))  # type: ignore[arg-type]
    gc._client = httpx.Client(transport=httpx.MockTransport(account))
    return gc


def _run(
    account: _Account, messages: list[SourceMessage], mode: str = "full", **config: Any
) -> None:
    cfg = _config(**config)
    ctx = JobContext(
        user=cfg.users[0], source=_Source(messages), dest_gc=_gc(account), mode=mode, config=cfg,
    )
    run_mail(ctx)


def _store(account: _Account, **config: Any) -> AttachmentStore:
    cfg = _config(**config)
    return AttachmentStore(_gc(account), cfg.destination, cfg.users[0], OID, ADAM)


def _rows() -> dict[str, tuple[str, str | None, str | None]]:
    with session_scope() as s:
        rows = s.execute(
            select(ItemMap.source_id, ItemMap.status, ItemMap.dest_id, ItemMap.last_error)
        ).all()
    return {r[0]: (r[1], r[2], r[3]) for r in rows}


def _text(data: bytes) -> str:
    return " ".join(data.decode().split())


@pytest.fixture(autouse=True)
def _state(tmp_path: Path) -> None:
    init_db(tmp_path / "state.db")  # one state database per test; passes in a test share it


# ── a new import ──────────────────────────────────────────────────────────────


def test_an_attachment_the_mailbox_cannot_take_goes_to_the_owners_onedrive(
    caplog: pytest.LogCaptureFixture,
) -> None:
    account = _Account()
    with caplog.at_level("INFO"):
        _run(account, [_message("m1", ("plan.pdf", BIG), ("notes.pdf", b"short"))])

    # The file is in the drive, whole, in a folder named after the message...
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}
    # ...and the message has everything else, with a note that says where.
    attached = account.attachments()
    assert sorted(attached) == ["notes.pdf", "plan.pdf (in OneDrive).txt"]
    note = _text(attached["plan.pdf (in OneDrive).txt"])
    assert f"saved to your OneDrive instead, in this folder: {FOLDER} File: plan.pdf" in note
    assert "not copied" not in note and "administrator" not in note

    assert _rows() == {"m1": ("done", "msg-1", SAVED)}
    with session_scope() as s:
        assert count_items_left_incomplete(s) == 0  # nothing is missing at the destination
        assert count_items_kept_elsewhere(s) == 1
        assert get_cursor(s, SRC, "mail") == "cursor-2"
        assert get_folder(s, SRC, FOLDER_WORKLOAD, "m1") == (
            next(i for i, item in account.items.items() if item["name"].endswith("drawings")),
            FOLDER,
        )
    # The mailbox was never offered the file, in one piece or in a session.
    assert not account.asked("createUploadSession")
    assert account.mailbox_writes() == [f"POST /v1.0/users/{OID}/mailFolders/inbox/messages"]
    said = " ".join(caplog.text.split())
    assert "Message m1 imported with plan.pdf (3.0 MB) in the OneDrive instead" in said
    assert (
        f"1 attachment(s) over 3 MB of {SRC} are in the OneDrive of {ADAM}, "
        f"under '{ROOT_FOLDER}'" in said
    )
    assert "imported without" not in said


def test_a_file_over_4_mb_goes_up_in_pieces_to_a_url_that_gets_no_token(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(files, "_CHUNK_SIZE", 2 * 1024 * 1024)
    large = bytes(range(256)) * (5 * 4096)  # 5 MiB that is not one repeated byte
    account = _Account()
    _run(account, [_message("m1", ("survey.pdf", large))])

    assert account.stored() == {f"{FOLDER}/survey.pdf": large}
    (session,) = account.sessions.values()
    # Replace, not rename: a retry writes over the file instead of next to it.
    assert session["conflict"] == "replace" and session["chunks"] == 3
    assert not account.asked(":/content")  # (the model fails a token sent to the upload URL)
    assert "survey.pdf (in OneDrive).txt" in account.attachments()


def test_the_files_workload_still_gets_a_free_name_for_a_file_that_is_there() -> None:
    account = _Account()
    account.items["dir"] = {"name": "Reports", "parent": None, "data": None}
    upload_large_file(_gc(account), f"users/{OID}/drive", OID, "dir", "q4.pdf", b"data")
    (session,) = account.sessions.values()
    assert session["conflict"] == "rename"


def test_nothing_is_asked_of_the_drive_for_mail_that_fits() -> None:
    account = _Account()
    _run(account, [_message("m1", ("fits.pdf", b"x" * _3MB)), _message("m2")])
    assert sorted(account.attachments("msg-1")) == ["fits.pdf"]
    assert not account.asked("/drive") and account.items == {}
    assert _rows() == {"m1": ("done", "msg-1", None), "m2": ("done", "msg-2", None)}


def test_the_default_setting_never_touches_the_drive() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG))], oversize="placeholder")
    assert sorted(account.attachments()) == ["plan.pdf (not migrated).txt"]
    assert not account.asked("/drive")
    assert _rows() == {"m1": ("done", "msg-1", LEFT_OUT)}


def test_the_drive_is_looked_for_once_however_many_messages_need_it() -> None:
    account = _Account()
    _run(account, [
        _message(f"m{n}", ("plan.pdf", BIG), subject=f"Lot {n}") for n in (1, 2, 3)
    ])
    drive = f"/v1.0/users/{OID}/drive"
    asked = [
        f"{r.method} {r.url.path.removeprefix(drive)}"
        for r in account.requests if r.url.path.startswith(drive)
    ]
    assert asked.count("GET ") == 1  # is there a OneDrive?
    # The folder everything goes under: listed once, created once.
    assert asked.count("GET /root/children") == 1 and asked.count("POST /root/children") == 1
    # The year: listed once, created once; then one new folder per message.
    assert asked.count("GET /items/item-1/children") == 1
    assert asked.count("POST /items/item-1/children") == 1
    assert asked.count("POST /items/item-2/children") == 3
    assert account.folders() == [
        ROOT_FOLDER,
        f"{ROOT_FOLDER}/2025",
        f"{ROOT_FOLDER}/2025/2025-12-09 Lot 1",
        f"{ROOT_FOLDER}/2025/2025-12-09 Lot 2",
        f"{ROOT_FOLDER}/2025/2025-12-09 Lot 3",
    ]
    assert account.written == ["plan.pdf"] * 3


def test_two_messages_that_look_alike_get_a_folder_each() -> None:
    first, second = b"1" * (_3MB + 1), b"2" * (_3MB + 1)
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", first)), _message("m2", ("plan.pdf", second))])

    # Same day, same subject, same file name: neither replaces the other.
    assert account.stored() == {
        f"{FOLDER}/plan.pdf": first,
        f"{FOLDER} 1/plan.pdf": second,
    }
    assert f"in this folder: {FOLDER} 1 File:" in _text(
        account.attachments("msg-2")["plan.pdf (in OneDrive).txt"]
    )
    assert f"folder '{FOLDER} 1':" in (_rows()["m2"][2] or "")


def test_two_attachments_with_one_name_are_both_kept() -> None:
    first, second = b"1" * (_3MB + 1), b"2" * (_3MB + 1)
    account = _Account()
    _run(account, [_message("m1", ("scan.pdf", first), ("Scan.PDF", second))])
    assert account.stored() == {
        f"{FOLDER}/scan.pdf": first,
        f"{FOLDER}/Scan (2).PDF": second,
    }


def test_a_copy_of_the_message_in_a_second_folder_does_not_upload_the_file_again() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG), folders=("Inbox", "Projects"))])
    assert account.mail["msg-2"]["folder"] == "F-Projects"
    assert account.written == ["plan.pdf"] and len(account.folders()) == 3
    for message_id in ("msg-1", "msg-2"):  # both copies say where the file is
        assert FOLDER in _text(account.attachments(message_id)["plan.pdf (in OneDrive).txt"])


def test_mime_mode_saves_them_too() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG), ("notes.pdf", b"short"))], import_mode="mime")
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}
    assert sorted(account.attachments()) == ["notes.pdf", "plan.pdf (in OneDrive).txt"]
    assert _rows() == {"m1": ("done", "msg-1", SAVED)}


def test_a_405_at_runtime_in_another_cloud_is_answered_the_same_way() -> None:
    # A cloud that should have attachment upload sessions and refuses one: the
    # message exists by then, and the file still ends up with its owner.
    account = _Account(host="graph.microsoft.com")
    _run(account, [_message("m1", ("plan.pdf", BIG))], cloud="global")
    assert len(account.asked("/attachments/createUploadSession")) == 1
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}
    assert sorted(account.attachments()) == ["plan.pdf (in OneDrive).txt"]
    assert account.removed_mail == [] and _rows() == {"m1": ("done", "msg-1", SAVED)}


def test_an_import_that_fails_after_the_upload_reuses_the_folder_on_the_retry() -> None:
    account = _Account()
    account.refuse_creates = 1  # the file is saved, then the mailbox refuses the message
    _run(account, [_message("m1", ("plan.pdf", BIG))])
    assert _rows()["m1"][0] == "failed" and account.mail == {}
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}

    _run(account, [_message("m1", ("plan.pdf", BIG))])
    assert _rows() == {"m1": ("done", "msg-1", SAVED)}
    # Written again over itself, in the folder the first attempt made.
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}
    assert account.written == ["plan.pdf", "plan.pdf"] and len(account.folders()) == 3


# ── when it cannot be saved ───────────────────────────────────────────────────


def test_an_account_without_a_onedrive_is_migrated_with_the_plain_note(
    monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    monkeypatch.setattr(files, "_PROVISION_WAITS", (0, 0))
    account = _Account()
    account.has_drive = False
    with caplog.at_level("WARNING"):
        _run(account, [
            _message("m1", ("plan.pdf", BIG)), _message("m2", ("plan.pdf", BIG)),
        ])

    for message_id in ("msg-1", "msg-2"):
        assert sorted(account.attachments(message_id)) == ["plan.pdf (not migrated).txt"]
    assert _rows() == {
        "m1": ("done", "msg-1", LEFT_OUT), "m2": ("done", "msg-2", LEFT_OUT),
    }
    with session_scope() as s:
        assert count_items_left_incomplete(s) == 2 and count_items_kept_elsewhere(s) == 0
        assert get_cursor(s, SRC, "mail") == "cursor-2"  # migrated: nothing failed
    # Looked for, requested and waited for once, not once per message.
    assert len(account.asked(f"/users/{OID}/drive")) == 2
    assert len(account.asked("/sites/root")) == 1
    said = " ".join(caplog.text.split())
    assert said.count("are not saved to OneDrive in this run") == 1
    assert f"'{ADAM}' has no OneDrive" in said and "provision-onedrive" in said
    assert "They could not be saved to the OneDrive either" in said


def test_a_shared_mailbox_is_never_asked_for_a_onedrive(
    caplog: pytest.LogCaptureFixture,
) -> None:
    account = _Account()
    with caplog.at_level("WARNING"):
        _run(account, [_message("m1", ("plan.pdf", BIG))], shared=True)
    assert not account.asked("/drive") and not account.asked("/sites")
    assert sorted(account.attachments()) == ["plan.pdf (not migrated).txt"]
    assert _rows() == {"m1": ("done", "msg-1", LEFT_OUT)}
    assert f"{ADAM} is a shared mailbox and has no OneDrive" in " ".join(caplog.text.split())


def test_a_drive_the_app_may_not_read_costs_one_request_not_one_per_message(
    caplog: pytest.LogCaptureFixture,
) -> None:
    account = _Account()

    def denied(req: httpx.Request) -> httpx.Response:
        if "/drive" in req.url.path:
            account.requests.append(req)
            return _error(403, "accessDenied")
        return account(req)

    cfg = _config()
    gc = GraphClient(token_provider=_Tokens(HOST))  # type: ignore[arg-type]
    gc._client = httpx.Client(transport=httpx.MockTransport(denied))
    messages = [_message("m1", ("plan.pdf", BIG)), _message("m2", ("plan.pdf", BIG))]
    with caplog.at_level("WARNING"):
        run_mail(JobContext(
            user=cfg.users[0], source=_Source(messages), dest_gc=gc, mode="full", config=cfg,
        ))
    assert len(account.asked("/drive")) == 1
    assert [row[0] for row in _rows().values()] == ["done", "done"]
    assert "its OneDrive could not be opened" in " ".join(caplog.text.split())


def test_one_refused_upload_leaves_only_that_attachment_out() -> None:
    other = b"O" * (_3MB + 1)
    account = _Account()
    account.refuse_uploads = {"plan.pdf"}
    _run(account, [_message("m1", ("plan.pdf", BIG), ("other.pdf", other))])

    assert account.stored() == {f"{FOLDER}/other.pdf": other}
    assert sorted(account.attachments()) == [
        "other.pdf (in OneDrive).txt", "plan.pdf (not migrated).txt",
    ]
    assert _rows()["m1"][2] == (
        "attachment(s) over 3 MB left out: plan.pdf (3.0 MB); "
        f"attachment(s) over 3 MB saved to OneDrive folder '{FOLDER}': other.pdf (3.0 MB) "
        "| subject: Site drawings"
    )
    with session_scope() as s:  # it is in both lists until the rest is saved
        assert count_items_left_incomplete(s) == 1 and count_items_kept_elsewhere(s) == 1

    # The next pass that lists the message saves what is still missing, into
    # the folder it already has, and leaves the mailbox alone.
    account.refuse_uploads = set()
    account.forget()
    _run(account, [_message("m1", ("plan.pdf", BIG), ("other.pdf", other))])
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG, f"{FOLDER}/other.pdf": other}
    assert len(account.folders()) == 3 and account.mailbox_writes() == []
    assert _rows()["m1"][2] == (
        f"attachment(s) over 3 MB saved to OneDrive folder '{FOLDER}': plan.pdf (3.0 MB), "
        "other.pdf (3.0 MB) | subject: Site drawings"
    )
    with session_scope() as s:
        assert count_items_left_incomplete(s) == 0 and count_items_kept_elsewhere(s) == 1


# ── messages an earlier pass migrated with only a note ────────────────────────


def test_a_later_pass_saves_what_an_earlier_one_left_out(
    caplog: pytest.LogCaptureFixture,
) -> None:
    account = _Account()
    messages = [_message("m1", ("plan.pdf", BIG)), _message("m2")]
    _run(account, messages, oversize="placeholder")
    assert _rows() == {"m1": ("done", "msg-1", LEFT_OUT), "m2": ("done", "msg-2", None)}
    before = account.attachments()

    account.forget()
    with caplog.at_level("INFO"):
        _run(account, messages)  # the setting changed; the same state database
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}
    # Still the same migrated message, and nothing in the mailbox was written.
    assert _rows() == {"m1": ("done", "msg-1", SAVED), "m2": ("done", "msg-2", None)}
    assert account.mailbox_writes() == [] and account.attachments() == before
    assert len(account.mail) == 2
    assert "1 of the messages had been migrated without them by an earlier pass" in " ".join(
        caplog.text.split()
    )

    account.forget()
    _run(account, messages)  # and once saved, it is not looked at again
    assert [r.url.path for r in account.requests] == [f"/v1.0/users/{ADAM}"]  # who is this


def test_a_refused_upload_does_not_stop_the_other_attachments_of_that_message() -> None:
    other = b"O" * (_3MB + 1)
    messages = [_message("m1", ("plan.pdf", BIG), ("other.pdf", other))]
    account = _Account()
    _run(account, messages, oversize="placeholder")

    account.refuse_uploads = {"plan.pdf"}  # the first one the later pass tries
    _run(account, messages)
    assert account.stored() == {f"{FOLDER}/other.pdf": other}
    assert _rows()["m1"][2] == (
        "attachment(s) over 3 MB left out: plan.pdf (3.0 MB); "
        f"attachment(s) over 3 MB saved to OneDrive folder '{FOLDER}': other.pdf (3.0 MB) "
        "| subject: Site drawings"
    )


def test_only_the_messages_with_a_note_are_read_from_the_source_again() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG)), _message("m2")], oversize="placeholder")

    read: list[str] = []

    def lazy(source_id: str, *attached: tuple[str, bytes]) -> SourceMessage:
        def load() -> bytes:
            read.append(source_id)
            return _raw(source_id, *attached)

        return SourceMessage(  # as the Microsoft 365 connector lists it: no content yet
            source_id=source_id, raw_mime=b"", folder_paths=["Inbox"], subject="Site drawings",
            load_mime=load, state_hash=mail_state_hash(True, False, []),
        )

    _run(account, [lazy("m1", ("plan.pdf", BIG)), lazy("m2")], mode="full")
    assert read == ["m1"]
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}
    assert _rows()["m1"] == ("done", "msg-1", SAVED)


def test_a_message_that_left_the_source_keeps_its_note() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG))], oversize="placeholder")
    gone = SourceMessage(
        source_id="m1", raw_mime=b"", folder_paths=["Inbox"], load_mime=lambda: None,
        state_hash=mail_state_hash(True, False, []),
    )
    _run(account, [gone])
    assert _rows() == {"m1": ("done", "msg-1", LEFT_OUT)} and account.stored() == {}


def test_a_message_the_source_cannot_hand_over_keeps_its_note_and_stays_done() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG))], oversize="placeholder")

    def unreadable() -> bytes:
        raise RuntimeError("503 from the source")

    broken = SourceMessage(
        source_id="m1", raw_mime=b"", folder_paths=["Inbox"], load_mime=unreadable,
        state_hash=mail_state_hash(True, False, []),
    )
    _run(account, [broken])
    assert _rows() == {"m1": ("done", "msg-1", LEFT_OUT)}
    with session_scope() as s:
        assert get_cursor(s, SRC, "mail") == "cursor-2"  # an extra: it holds nothing back


def test_a_delta_replays_state_and_keeps_the_record_of_where_the_file_is() -> None:
    account = _Account()
    _run(account, [_message("m1", ("plan.pdf", BIG), unread=True)], oversize="placeholder")
    _run(account, [_message("m1", ("plan.pdf", BIG))], mode="delta")  # read since then
    assert account.patched == [("msg-1", {"isRead": True})]
    assert _rows() == {"m1": ("done", "msg-1", SAVED)}
    assert account.stored() == {f"{FOLDER}/plan.pdf": BIG}


def test_a_folder_its_owner_deleted_is_made_again() -> None:
    account = _Account()
    label = ("Site drawings", "2025-12-09")
    _store(account).for_message("m1", lambda: label).save("plan.pdf", "application/pdf", b"one")
    with session_scope() as s:
        first = get_folder(s, SRC, FOLDER_WORKLOAD, "m1")
    assert first is not None and first[1] == FOLDER

    for item_id in [first[0], *(i for i, it in account.items.items() if it["parent"] == first[0])]:
        del account.items[item_id]
    saved = _store(account).for_message("m1", lambda: label).save(
        "plan.pdf", "application/pdf", b"one"
    )
    assert saved == FOLDER and account.stored() == {f"{FOLDER}/plan.pdf": b"one"}
    with session_scope() as s:
        again = get_folder(s, SRC, FOLDER_WORKLOAD, "m1")
    assert again is not None and again[0] != first[0]  # the record follows the new folder


def test_a_folder_that_was_never_recorded_is_not_adopted_by_name() -> None:
    # Whatever sits at the path already belongs to another message or to the
    # owner: a message without a recorded folder always gets a new one.
    account = _Account()
    label = ("Site drawings", "2025-12-09")
    _store(account).for_message("m1", lambda: label).save("plan.pdf", "application/pdf", b"one")
    with session_scope() as s:
        s.execute(FolderMap.__table__.delete())  # e.g. the state database was started over
    saved = _store(account).for_message("m1", lambda: label).save(
        "plan.pdf", "application/pdf", b"two"
    )
    assert saved == f"{FOLDER} 1"
    assert account.stored() == {f"{FOLDER}/plan.pdf": b"one", f"{FOLDER} 1/plan.pdf": b"two"}


def test_the_record_is_per_mapping_and_message() -> None:
    with session_scope() as s:
        upsert_folder(s, SRC, FOLDER_WORKLOAD, "m1", "item-9", "Somewhere/Else")
        upsert_folder(s, SRC, "mail", "Inbox", "F-inbox", "Inbox")
    with session_scope() as s:
        assert get_folder(s, SRC, FOLDER_WORKLOAD, "m1") == ("item-9", "Somewhere/Else")
        assert get_folder(s, SRC, FOLDER_WORKLOAD, "m2") is None
        assert get_folder(s, "bea@src.example", FOLDER_WORKLOAD, "m1") is None


# ── names ─────────────────────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("subject", "day", "folder"),
    [
        ("Re: Q4/plan? <final>", "2026-11-02", "2026/2026-11-02 Re_ Q4_plan_ _final_"),
        ("", "2026-11-02", "2026/2026-11-02 (no subject)"),
        ("Budget", "", "Undated/Budget"),
        ("x" * 300, "2026-11-02", "2026/2026-11-02 " + "x" * 80),
        ("  spaced \t out  ", "2026-11-02", "2026/2026-11-02 spaced out"),
        ("Ends with dots...", "2026-11-02", "2026/2026-11-02 Ends with dots"),
    ],
)
def test_a_folder_is_named_after_the_day_and_the_subject(
    subject: str, day: str, folder: str
) -> None:
    account = _Account()  # (the model refuses a name OneDrive would refuse)
    saved = _store(account).for_message("m1", lambda: (subject, day)).save(
        "a.pdf", "application/pdf", b"data"
    )
    assert saved == f"{ROOT_FOLDER}/{folder}"
    assert account.stored() == {f"{ROOT_FOLDER}/{folder}/a.pdf": b"data"}


def test_a_file_name_onedrive_would_refuse_is_cleaned() -> None:
    account = _Account()
    keeper = _store(account).for_message("m1", lambda: ("S", "2026-11-02"))
    keeper.save('fig 1: "a/b"?.pdf', "application/pdf", b"1")
    keeper.save("", "application/octet-stream", b"2")
    assert sorted(path.rsplit("/", 1)[1] for path in account.stored()) == [
        "attachment", "fig 1_ _a_b_.pdf",
    ]


def test_the_label_is_read_from_the_headers_in_utc() -> None:
    raw = (
        b"Received: from a by b; Mon, 2 Nov 2026 23:30:00 -0500\r\n"
        b"Subject: =?utf-8?q?Caf=C3=A9?=\r\n   plan\r\n"
        b"Date: Mon, 2 Nov 2026 09:00:00 +0000\r\n"
        b"\r\n"
        b"Subject: not this one\r\n"
    )
    assert message_label(raw) == ("Café plan", "2026-11-03")  # when it arrived, in UTC
    assert message_label(b"Date: Mon, 2 Nov 2026 09:00:00 +0000\n\nbody") == ("", "2026-11-02")
    assert message_label(b"X-Other: 1\r\n\r\nbody") == ("", "")
