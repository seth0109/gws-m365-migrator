"""`migrator cleanup-incomplete` and `migrator dedupe`: taking messages out of
destination mailboxes that should not be there.

Both run against a stateful model of a destination tenant behind a real
`GraphClient`, so every request is checked: which mailbox, which `$select`,
and above all that the only write either command ever makes is a move to
Deleted Items — the model answers any DELETE or PATCH with a test failure.

The cleanup takes its message ids from the log of the earlier runs: the lines
are built here from the real httpx error through the job's own format string,
and one test pins the line as a server wrote it. The tests cover which lines
count, each reason a copy is kept, and the command's output and exit code.

The dedupe reads the mailbox: what makes two messages the same, which copy
stays, the folders that are not searched, a listing that returns one message
twice, and what happens when a move is refused or a mailbox cannot be read.
"""
from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

import httpx
import pytest
import yaml
from typer.testing import CliRunner

from migrator import cleanup, dedupe
from migrator.auth.ms_auth import MSTokenProvider
from migrator.cli import app
from migrator.config import Config, UserMapping
from migrator.listing import cell
from migrator.microsoft import graph_client
from migrator.microsoft.graph_client import GraphClient
from migrator.microsoft.mailbox import LISTED_PROPERTIES
from migrator.state.db import init_db, session_scope, upsert_item

HOST = "graph.microsoft.us"
GRAPH = f"https://{HOST}/v1.0"
ADAM, BEA = "adam@dst.example", "bea@dst.example"


class _Tokens:
    graph_base = GRAPH

    def get_token(self, scope: str | None = None) -> str:
        return "tok"


def _error(status: int, code: str) -> httpx.Response:
    return httpx.Response(status, json={"error": {"code": code, "message": code}})


class _Tenant:
    """A destination tenant: accounts, their mail folders and messages."""

    def __init__(self) -> None:
        self.accounts: dict[str, str] = {}  # sign-in name -> object id
        self.folders: dict[str, dict[str, tuple[str, str | None]]] = {}  # id -> (name, parent)
        self.messages: dict[str, dict[str, dict[str, Any]]] = {}
        self.moved: list[tuple[str, str]] = []  # (account id, message id it had)
        self.refuse_moves: set[str] = set()  # message ids whose move is a 403
        self.unreadable: set[str] = set()  # account ids whose folders cannot be listed
        self.vanishing: set[str] = set()  # message ids that are gone once listed
        self.page: int | None = None  # messages to a page (None: all on one)
        self.overlap = False  # a page starts with the last message of the one before
        self.requests: list[httpx.Request] = []

    # -- building ----------------------------------------------------------- #
    def account(self, name: str) -> str:
        oid = f"oid-{name.split('@')[0]}"
        self.accounts[name] = oid
        self.folders[oid] = {
            "F-inbox": ("Inbox", None),
            "F-sent": ("Sent Items", None),
            "F-deleted": ("Deleted Items", None),
            "F-outbox": ("Outbox", None),
        }
        self.messages[oid] = {}
        return oid

    def folder(self, oid: str, name: str, parent: str | None = None) -> str:
        folder_id = f"F-{name.lower().replace(' ', '-')}"
        self.folders[oid][folder_id] = (name, parent)
        return folder_id

    def message(
        self,
        oid: str,
        message_id: str,
        folder: str = "F-inbox",
        *,
        mime_id: str | None = "<1@src>",
        subject: str = "Quarterly numbers",
        sent: str | None = "2026-11-02T09:00:00Z",
        created: str = "2026-12-01T10:00:00Z",
        attachments: tuple[int, ...] = (),
    ) -> str:
        self.messages[oid][message_id] = {
            "id": message_id, "parentFolderId": folder, "internetMessageId": mime_id,
            "subject": subject, "sentDateTime": sent, "receivedDateTime": sent,
            "createdDateTime": created, "hasAttachments": bool(attachments),
            "body": {"content": "never asked for"}, "_attachments": attachments,
        }
        return message_id

    def in_folder(self, oid: str, folder: str) -> list[str]:
        return sorted(m["id"] for m in self.messages[oid].values() if m["parentFolderId"] == folder)

    def writes(self) -> list[str]:
        return [f"{r.method} {r.url.path}" for r in self.requests if r.method != "GET"]

    def asked(self, fragment: str) -> list[httpx.Request]:
        return [r for r in self.requests if fragment in r.url.path]

    # -- answering ---------------------------------------------------------- #
    def __call__(self, req: httpx.Request) -> httpx.Response:
        self.requests.append(req)
        assert req.url.host == HOST, f"request left the destination cloud: {req.url}"
        assert req.headers["Authorization"] == "Bearer tok"
        parts = req.url.path.removeprefix("/v1.0/").split("/")
        assert parts[0] == "users", req.url
        if len(parts) == 1:  # the look for similar sign-in names after a 404
            return httpx.Response(200, json={"value": []})
        oid = parts[1] if parts[1] in self.folders else self.accounts.get(parts[1])
        if oid is None:
            return _error(404, "Request_ResourceNotFound")
        if len(parts) == 2:
            assert req.method == "GET"
            name = next(n for n, o in self.accounts.items() if o == oid)
            return httpx.Response(200, json={"id": oid, "userPrincipalName": name})
        if parts[2] == "mailFolders":
            assert req.method == "GET", f"a folder was written to: {req.method} {req.url}"
            return self._folders(req, oid, parts[3:])
        assert parts[2] == "messages", req.url
        return self._message(req, oid, parts[3], parts[4:])

    def _folders(self, req: httpx.Request, oid: str, rest: list[str]) -> httpx.Response:
        folders = self.folders[oid]
        if not rest or rest[-1] == "childFolders":
            if oid in self.unreadable:
                return _error(403, "ErrorAccessDenied")
            assert req.url.params["$select"] == "id,displayName"
            parent = rest[0] if rest else None
            value = [
                {"id": fid, "displayName": name}
                for fid, (name, under) in folders.items() if under == parent
            ]
            return httpx.Response(200, json={"value": value})
        folder_id = {"deleteditems": "F-deleted", "outbox": "F-outbox"}.get(rest[0], rest[0])
        if folder_id not in folders:
            return _error(404, "ErrorItemNotFound")
        if len(rest) == 1:
            return httpx.Response(200, json=_selected(
                {"id": folder_id, "displayName": folders[folder_id][0]}, req.url.params["$select"]
            ))
        assert rest[1] == "messages", req.url
        skip = int(req.url.params.get("$skip", "0"))
        if not skip:
            assert req.url.params["$select"] == LISTED_PROPERTIES
            assert req.url.params["$top"] == "500"
        held = [m for m in self.messages[oid].values() if m["parentFolderId"] == folder_id]
        size = self.page or max(len(held), 1)
        body: dict[str, Any] = {
            "value": [_selected(m, LISTED_PROPERTIES) for m in held[skip:skip + size]]
        }
        if skip + size < len(held):
            following = skip + size - (1 if self.overlap else 0)
            body["@odata.nextLink"] = f"{req.url.copy_with(query=None)}?$skip={following}"
        for vanished in self.vanishing & set(self.messages[oid]):
            del self.messages[oid][vanished]
        return httpx.Response(200, json=body)

    def _message(
        self, req: httpx.Request, oid: str, message_id: str, rest: list[str]
    ) -> httpx.Response:
        message = self.messages[oid].get(message_id)
        if message is None:
            return _error(404, "ErrorItemNotFound")
        if not rest:
            assert req.method == "GET", f"a message was written to: {req.method} {req.url}"
            return httpx.Response(200, json=_selected(message, req.url.params["$select"]))
        if rest == ["attachments"]:
            assert req.method == "GET"
            # Without it Graph sends the content of every attachment.
            assert req.url.params["$select"] == "id,size"
            sizes = message["_attachments"]
            return httpx.Response(
                200, json={"value": [{"id": f"a{i}", "size": s} for i, s in enumerate(sizes)]}
            )
        assert rest == ["move"] and req.method == "POST", f"{req.method} {req.url}"
        assert json.loads(req.content) == {"destinationId": "deleteditems"}
        if message_id in self.refuse_moves:
            return _error(403, "ErrorAccessDenied")
        del self.messages[oid][message_id]
        moved = {**message, "id": f"{message_id}~moved", "parentFolderId": "F-deleted"}
        self.messages[oid][moved["id"]] = moved
        self.moved.append((oid, message_id))
        return httpx.Response(201, json=_selected(moved, LISTED_PROPERTIES))


def _selected(item: dict[str, Any], select: str) -> dict[str, Any]:
    """Only what was asked for, as Graph answers a `$select`."""
    return {name: item[name] for name in select.split(",")}


def _config_dict(tmp_path: Path, users: list[tuple[str, str]]) -> dict[str, Any]:
    return {
        "state_db": str(tmp_path / "state.db"),
        "log_file": None,
        "source": {"type": "imap", "host": "imap.example"},
        "destination": {
            "tenant_id": "dst-tenant", "client_id": "c", "client_secret": "s",
            "cloud": "gcc_high",
        },
        "users": [{"source_id": s, "dest_id": d} for s, d in users],
        "rate_limits": {
            "graph_requests_per_second": 1000,
            "graph_requests_per_mailbox_per_minute": 60000,
        },
    }


USERS = [("adam@src", ADAM), ("bea@src", BEA)]


def _setup(tmp_path: Path, users: list[tuple[str, str]] | None = None) -> Config:
    cfg = Config.model_validate(_config_dict(tmp_path, USERS if users is None else users))
    init_db(cfg.state_db)
    return cfg


def _gc(tenant: _Tenant) -> GraphClient:
    gc = GraphClient(token_provider=_Tokens())  # type: ignore[arg-type]
    gc._client = httpx.Client(transport=httpx.MockTransport(tenant))
    assert gc.base_url == GRAPH
    return gc


def _state(user: str, source_id: str, status: str, dest_id: str | None = None) -> None:
    with session_scope() as session:
        upsert_item(session, user, "mail", source_id, dest_id=dest_id, status=status)


def _rows(path: Path) -> list[dict[str, str]]:
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh))


def _failed_import(
    source: str,
    account: str,
    message: str,
    tail: str = "attachments/createUploadSession",
    status: int = 405,
    root: str = GRAPH,
) -> str:
    """The line the mail job logs for an import that raised httpx's error for a
    refused request: the job's format string over the real exception."""
    request = httpx.Request("POST", f"{root}/users/{account}/messages/{message}/{tail}")
    try:
        httpx.Response(status, request=request).raise_for_status()
    except httpx.HTTPStatusError as exc:
        return f"Failed message {source}: {exc}\n"
    raise AssertionError("not an error status")


def _log(tmp_path: Path, *lines: str) -> Path:
    path = tmp_path / "migrator.log"
    path.write_text("".join(lines), encoding="utf-8")
    return path


# ── cleanup: what the log says ────────────────────────────────────────────── #


def test_the_line_a_server_logged_is_read(tmp_path: Path) -> None:
    # As in the migrator.log of a GCC High run (made-up ids of the real shapes):
    # the job's line, with httpx's hint on a line of its own after it.
    source = "AAkALgAAAAAAHYQDEapmEc2byACqAC-EWg0AZ3dGq8t7SUmHk1e_AAAB"
    account = "0b7d7c1e-2f4a-4c58-9d0e-6a1f3b5c7d9e"
    message = "AAMkAGI2NGVhZTVlLTI1OGMtNDI4My1iZmE5LTBhZmQ0AAA_-93AAA="
    line = (
        f"Failed message {source}: Client error '405 Method Not Allowed' for url "
        f"'https://graph.microsoft.us/v1.0/users/{account}/messages/{message}/attachments/"
        "createUploadSession'\n"
        "For more information check: "
        "https://developer.mozilla.org/en-US/docs/Web/HTTP/Status/405\n"
    )
    failures, elsewhere = cleanup.read_failures([_log(tmp_path, line)], GRAPH)
    assert failures == [cleanup.LoggedFailure(source, account, message)] and elsewhere == 0
    # And the lines the other tests build are that line.
    assert _failed_import(source, account, message) == line


def test_only_imports_that_failed_on_a_message_s_attachments_count(tmp_path: Path) -> None:
    log = _log(
        tmp_path,
        'HTTP Request: POST https://graph.microsoft.us/v1.0/users/oid-adam/messages/M-0/'
        'attachments/createUploadSession "HTTP/1.1 405 Method Not Allowed"\n',
        # The client's own error line: it is also written for a request that
        # is retried and then succeeds, so it proves nothing about the import.
        f"Graph POST {GRAPH}/users/oid-adam/messages/M-0/attachments -> 503: busy | "
        "request body: <no body>\n",
        _failed_import("SRC-1", "oid-adam", "M-1"),
        _failed_import("SRC-1", "oid-adam", "M-1"),  # logged by two passes: one copy
        _failed_import("SRC-2", "oid-adam", "M-2", tail="attachments", status=413),
        # The create itself failed: no message was made.
        _failed_import("SRC-3", "oid-adam", "", tail="", status=400).replace(
            "/messages//", "/mailFolders/inbox/messages"
        ),
        "Failed to fetch message SRC-4 from source: 503\n",
        "Failed message SRC-5: The read operation timed out\n",
        # An IMAP source: its message keys contain spaces and colons.
        _failed_import("Sent Items:7:42", "oid-bea", "M-6"),
        # A later version: the copy could not be taken back either.
        _failed_import("SRC-7", "oid-bea", "M-7").rstrip("\n")
        + " (and the incomplete copy could not be removed from the destination: boom)\n",
        _failed_import("SRC-8", "oid-adam", "M-8", root="https://graph.microsoft.com/v1.0"),
    )
    failures, elsewhere = cleanup.read_failures([log], GRAPH)
    assert [(f.source_id, f.account_id, f.message_id) for f in failures] == [
        ("SRC-1", "oid-adam", "M-1"),
        ("SRC-2", "oid-adam", "M-2"),
        ("Sent Items:7:42", "oid-bea", "M-6"),
        ("SRC-7", "oid-bea", "M-7"),
    ]
    assert elsewhere == 1


def test_several_logs_are_read_as_one(tmp_path: Path) -> None:
    first = _log(tmp_path, _failed_import("SRC-1", "oid-adam", "M-1"))
    second = tmp_path / "older.log"
    second.write_bytes(
        b"\xff\xfe not utf-8 \n" + _failed_import("SRC-2", "oid-adam", "M-2").encode()
    )
    failures, _ = cleanup.read_failures([first, second], GRAPH + "/")
    assert [f.message_id for f in failures] == ["M-1", "M-2"]


# ── cleanup: what happens to each copy ────────────────────────────────────── #


def _incomplete(tmp_path: Path) -> tuple[Config, _Tenant, str, Path]:
    """Adam's Inbox holds an incomplete copy (M-part) and, migrated since, the
    complete one (M-full); the log names the incomplete one."""
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.account(BEA)
    tenant.message(oid, "M-part", attachments=(100,))
    tenant.message(oid, "M-full", attachments=(100, 300))
    _state("adam@src", "SRC-1", "done", "M-full")
    return cfg, tenant, oid, _log(tmp_path, _failed_import("SRC-1", oid, "M-part"))


def test_without_delete_the_copy_is_listed_and_nothing_is_changed(tmp_path: Path) -> None:
    cfg, tenant, oid, log = _incomplete(tmp_path)
    out = tmp_path / "cleanup_manifest.csv"
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], detail=out)

    assert result.logged == 1 and result.outcomes == {cleanup.REMOVE: 1}
    assert tenant.writes() == []
    assert tenant.in_folder(oid, "F-inbox") == ["M-full", "M-part"]
    assert _rows(out) == [{
        "dest_user": ADAM, "action": "remove", "subject": "Quarterly numbers",
        "received": "2026-11-02T09:00:00Z", "folder": "Inbox", "has_attachments": "yes",
        "note": "a complete copy was migrated since",
        "source_message_id": "SRC-1", "message_id": "M-part",
    }]


def test_delete_moves_the_copy_to_deleted_items(tmp_path: Path) -> None:
    cfg, tenant, oid, log = _incomplete(tmp_path)
    out = tmp_path / "cleanup_manifest.csv"
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True, detail=out)

    assert result.outcomes == {cleanup.REMOVED: 1}
    # One write, and it is the move: nothing is deleted, the complete copy stays.
    assert tenant.writes() == [f"POST /v1.0/users/{oid}/messages/M-part/move"]
    assert tenant.in_folder(oid, "F-inbox") == ["M-full"]
    assert tenant.in_folder(oid, "F-deleted") == ["M-part~moved"]
    assert _rows(out)[0]["action"] == "removed"

    # Run again: the copy is not at that id any more, and nothing else is touched.
    again = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True)
    assert again.outcomes == {cleanup.GONE: 1}
    assert len(tenant.moved) == 1


@pytest.mark.parametrize(
    ("status", "outcome"),
    [("failed", cleanup.NO_COMPLETE_COPY), (None, cleanup.NOT_IN_STATE)],
)
def test_a_copy_stays_until_its_message_has_a_complete_copy(
    tmp_path: Path, status: str | None, outcome: str
) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.account(BEA)
    tenant.message(oid, "M-part")
    if status:
        _state("adam@src", "SRC-1", status)
    log = _log(tmp_path, _failed_import("SRC-1", oid, "M-part"))
    out = tmp_path / "list.csv"

    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True, detail=out)
    assert result.outcomes == {outcome: 1}
    assert tenant.writes() == [] and tenant.in_folder(oid, "F-inbox") == ["M-part"]
    assert _rows(out)[0]["action"] == outcome


def test_the_copy_the_state_database_records_is_never_moved(tmp_path: Path) -> None:
    # A runtime 405 in a cloud that has upload sessions leaves a complete
    # message with a note; an import that then failed for another reason and
    # was retried could log its id.
    cfg, tenant, oid, _ = _incomplete(tmp_path)
    log = _log(tmp_path, _failed_import("SRC-1", oid, "M-full"))
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True)
    assert result.outcomes == {cleanup.RECORDED: 1}
    assert tenant.writes() == []


def test_a_copy_that_is_gone_or_in_deleted_items_is_left_alone(tmp_path: Path) -> None:
    cfg, tenant, oid, _ = _incomplete(tmp_path)
    tenant.message(oid, "M-binned", folder="F-deleted")
    _state("adam@src", "SRC-2", "done", "M-other")
    log = _log(
        tmp_path,
        _failed_import("SRC-1", oid, "M-filed-elsewhere"),
        _failed_import("SRC-2", oid, "M-binned"),
    )
    out = tmp_path / "list.csv"
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True, detail=out)
    assert result.outcomes == {cleanup.GONE: 1, cleanup.IN_DELETED_ITEMS: 1}
    assert tenant.writes() == []
    assert [(r["action"], r["folder"]) for r in _rows(out)] == [
        ("gone", ""), ("in deleted items", "Deleted Items"),
    ]


def test_only_the_accounts_of_the_run_are_looked_at(tmp_path: Path) -> None:
    cfg, tenant, oid, _ = _incomplete(tmp_path)
    bea = tenant.accounts[BEA]
    tenant.message(bea, "M-bea")
    _state("bea@src", "SRC-9", "done", "M-bea-full")
    log = _log(
        tmp_path, _failed_import("SRC-1", oid, "M-part"), _failed_import("SRC-9", bea, "M-bea")
    )
    result = cleanup.cleanup_incomplete(
        cfg, _gc(tenant), [log], [cfg.users[0]], delete=True
    )
    assert result.logged == 2 and result.other_accounts == 1 and result.mailboxes == 1
    assert tenant.moved == [(oid, "M-part")]
    assert not tenant.asked(bea) and not tenant.asked(BEA)


def test_state_is_found_under_any_mapping_into_the_account(tmp_path: Path) -> None:
    # Two source mailboxes migrated into one account: the log names the
    # account, the state is under the second mapping.
    cfg = _setup(tmp_path, [("adam@src", ADAM), ("archive@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.message(oid, "M-part")
    _state("archive@src", "SRC-1", "done", "M-full")
    log = _log(tmp_path, _failed_import("SRC-1", oid.upper(), "M-part"))
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True)
    assert result.mailboxes == 1 and result.outcomes == {cleanup.REMOVED: 1}


def test_a_refused_move_is_that_copy_s_outcome(tmp_path: Path) -> None:
    cfg, tenant, oid, _ = _incomplete(tmp_path)
    tenant.message(oid, "M-part-2", mime_id="<2@src>")
    _state("adam@src", "SRC-2", "done", "M-full-2")
    tenant.refuse_moves = {"M-part"}
    log = _log(
        tmp_path, _failed_import("SRC-1", oid, "M-part"), _failed_import("SRC-2", oid, "M-part-2")
    )
    out = tmp_path / "list.csv"
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log], delete=True, detail=out)
    assert result.outcomes == {cleanup.FAILED: 1, cleanup.REMOVED: 1}
    assert tenant.moved == [(oid, "M-part-2")]
    assert _rows(out)[0]["note"].startswith("Client error '403 Forbidden'")


def test_an_account_that_does_not_resolve_is_counted(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    cfg, tenant, oid, log = _incomplete(tmp_path)
    del tenant.accounts[BEA]
    result = cleanup.cleanup_incomplete(cfg, _gc(tenant), [log])
    assert result.failed_accounts == 1 and result.outcomes == {cleanup.REMOVE: 1}
    assert f"no user '{BEA}'" in caplog.text


def test_a_log_that_names_nothing_contacts_nobody(tmp_path: Path) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    out = tmp_path / "list.csv"
    result = cleanup.cleanup_incomplete(
        cfg, _gc(tenant), [_log(tmp_path, "Completed mail\n")], delete=True, detail=out
    )
    assert result.logged == 0 and not tenant.requests
    assert _rows(out) == []


# ── cleanup: the command ──────────────────────────────────────────────────── #


def _command(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, tenant: _Tenant, *args: str,
    log_file: Path | None = None,
) -> tuple[int, str]:
    """A housekeeping command for adam and bea; exit code and output."""
    real_client = httpx.Client
    monkeypatch.setattr(
        graph_client.httpx, "Client",
        lambda **_kw: real_client(transport=httpx.MockTransport(tenant)),
    )
    monkeypatch.setattr(MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens()))
    # The real one attaches a file handler to the log this command reads.
    monkeypatch.setattr("migrator.cli._setup_logging", lambda level, log_file: None)
    config = tmp_path / "config.yaml"
    settings = _config_dict(tmp_path, USERS)
    settings["log_file"] = str(log_file) if log_file else None
    config.write_text(yaml.safe_dump(settings), encoding="utf-8")
    result = CliRunner().invoke(app, [args[0], "--config", str(config), *args[1:]],
                                env={"COLUMNS": "400"})
    return result.exit_code, " ".join(result.output.split())


def test_cleanup_command_lists_then_moves(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    _, tenant, oid, log = _incomplete(tmp_path)
    tenant.message(oid, "M-waiting", mime_id="<2@src>")
    _state("adam@src", "SRC-2", "failed")
    log.write_text(
        log.read_text(encoding="utf-8")
        + _failed_import("SRC-2", oid, "M-waiting")
        + _failed_import("SRC-3", oid, "M-long-gone"),
        encoding="utf-8",
    )
    out = tmp_path / "cleanup_manifest.csv"
    args = ("cleanup-incomplete", "--log", str(log), "--output", str(out))

    code, text = _command(tmp_path, monkeypatch, tenant, *args)
    assert code == 0
    assert "names 3 incomplete copy(ies) left by failed imports." in text
    assert "1 can be moved to Deleted Items" in text
    assert "1 no longer there" in text
    assert "1 kept: the message has no complete copy yet." in text
    assert "Nothing was changed. Run the command again with --delete to move them." in text
    assert tenant.writes() == [] and len(_rows(out)) == 3

    code, text = _command(tmp_path, monkeypatch, tenant, *args, "--delete")
    assert code == 0
    assert "1 moved to Deleted Items" in text and "Nothing was changed" not in text
    assert tenant.moved == [(oid, "M-part")]
    assert tenant.in_folder(oid, "F-inbox") == ["M-full", "M-waiting"]


def test_cleanup_command_reads_the_config_s_log_by_default(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _, tenant, oid, log = _incomplete(tmp_path)
    monkeypatch.chdir(tmp_path)  # the default --output is written here
    code, text = _command(tmp_path, monkeypatch, tenant, "cleanup-incomplete", log_file=log)
    assert code == 0 and "1 can be moved to Deleted Items" in text
    assert (tmp_path / "cleanup_manifest.csv").is_file()


def test_cleanup_command_without_a_log_checks_nothing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    tenant = _Tenant()
    code, text = _command(tmp_path, monkeypatch, tenant, "cleanup-incomplete")
    assert code == 1 and "The config sets no log_file" in text

    missing = tmp_path / "not-there.log"
    code, text = _command(
        tmp_path, monkeypatch, tenant, "cleanup-incomplete", log_file=missing
    )
    assert code == 1 and "There is no log at" in text and "Nothing was checked." in text
    assert "Traceback" not in text and not tenant.requests
    assert not missing.exists()  # and looking for it did not create it


def test_cleanup_command_exits_1_when_a_copy_could_not_be_moved(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _, tenant, oid, log = _incomplete(tmp_path)
    tenant.refuse_moves = {"M-part"}
    code, text = _command(
        tmp_path, monkeypatch, tenant, "cleanup-incomplete", "--log", str(log),
        "--output", str(tmp_path / "list.csv"), "--delete",
    )
    assert code == 1 and "1 could not be checked or moved" in text


def test_cleanup_command_says_when_the_log_is_of_another_cloud(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _setup(tmp_path)
    tenant = _Tenant()
    log = _log(
        tmp_path,
        _failed_import("SRC-1", "oid-adam", "M-1", root="https://graph.microsoft.com/v1.0"),
    )
    code, text = _command(
        tmp_path, monkeypatch, tenant, "cleanup-incomplete", "--log", str(log),
        "--output", str(tmp_path / "list.csv"),
    )
    assert code == 0 and "there is nothing to clean up" in text
    assert "1 failed import(s) in the log were made on another Graph service" in text
    assert not tenant.requests


# ── dedupe: the rule ──────────────────────────────────────────────────────── #


def _listed(message_id: str, **changes: Any) -> dict[str, Any]:
    return {
        "id": message_id, "internetMessageId": "<1@src>", "subject": "Quarterly numbers",
        "sentDateTime": "2026-11-02T09:00:00Z", **changes,
    }


def test_same_message_id_sent_time_and_subject_make_a_duplicate() -> None:
    groups = dedupe.duplicate_groups([
        _listed("A"),
        _listed("B", subject="  quarterly   NUMBERS "),  # as a client re-spaced it
        _listed("C", subject="[list] Quarterly numbers"),  # handed back by a mailing list
        _listed("D", sentDateTime="2026-11-03T09:00:00Z"),  # a sender reusing its Message-ID
        _listed("E", internetMessageId="<2@src>"),
    ])
    assert [[m["id"] for m in group] for group in groups] == [["A", "B"]]


def test_a_message_without_a_message_id_is_never_matched() -> None:
    same = {"subject": "Draft", "sentDateTime": None}
    assert dedupe.duplicate_groups([
        _listed("A", internetMessageId=None, **same),
        _listed("B", internetMessageId=None, **same),
        _listed("C", internetMessageId="  ", **same),
    ]) == []


def test_a_message_listed_twice_is_one_message() -> None:
    assert dedupe.duplicate_groups([_listed("A"), _listed("A")]) == []


def _copy(message_id: str, **changes: Any) -> dedupe.Copy:
    values: dict[str, Any] = {
        "subject": "s", "sent": "", "received": "", "internet_message_id": "<1@src>",
        "created": "2026-12-01T10:00:00Z", "has_attachments": False, **changes,
    }
    return dedupe.Copy(id=message_id, **values)


def test_the_copy_with_the_most_attachment_content_stays() -> None:
    # Older, and the one the migration recorded, but it holds less.
    partial = _copy("A", created="2026-11-30T00:00:00Z", recorded=True, attachment_bytes=100)
    full = _copy("B", attachment_bytes=400)
    assert dedupe.choose([partial, full]) == (full, dedupe.MOST_CONTENT)


def test_among_equal_copies_the_recorded_one_stays_then_the_oldest() -> None:
    older = _copy("A", created="2026-11-30T00:00:00Z", attachment_bytes=400)
    recorded = _copy("B", recorded=True, attachment_bytes=400)
    newest = _copy("C", created="2026-12-05T00:00:00Z", attachment_bytes=400)
    assert dedupe.choose([older, recorded, newest]) == (recorded, dedupe.IS_RECORDED)
    assert dedupe.choose([newest, older]) == (older, dedupe.IS_OLDEST)


# ── dedupe: a mailbox ─────────────────────────────────────────────────────── #


def _duplicated(tmp_path: Path) -> tuple[Config, _Tenant, str]:
    """Adam's mailbox, with the same message twice in a sub-folder and a few
    things that only look like duplicates."""
    cfg = _setup(tmp_path, [("adam@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    projects = tenant.folder(oid, "Projects")
    apollo = tenant.folder(oid, "Apollo", parent=projects)
    tenant.message(oid, "M-first", apollo, created="2026-12-01T10:00:00Z")
    tenant.message(oid, "M-again", apollo, created="2026-12-09T10:00:00Z")
    # Sent to himself: in Sent Items and in the Inbox, as it should be.
    tenant.message(oid, "M-sent", "F-sent", mime_id="<self@src>")
    tenant.message(oid, "M-received", "F-inbox", mime_id="<self@src>")
    # Twice in Deleted Items and in the Outbox: not searched.
    for folder in ("F-deleted", "F-outbox"):
        tenant.message(oid, f"M-{folder}-1", folder, mime_id="<gone@src>")
        tenant.message(oid, f"M-{folder}-2", folder, mime_id="<gone@src>")
    return cfg, tenant, oid


def test_duplicates_are_found_within_a_folder_and_only_listed(tmp_path: Path) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    out = tmp_path / "dedupe_manifest.csv"
    result = dedupe.dedupe_mail(cfg, _gc(tenant), detail=out)

    assert (result.mailboxes, result.messages) == (1, 4)
    assert (result.duplicated, result.extra, result.removed) == (1, 1, 0)
    assert result.by_user == {ADAM: (1, 1)}
    assert tenant.writes() == []
    # No message had attachments, so none were asked for.
    assert not tenant.asked("/attachments")
    assert not tenant.asked("F-deleted/messages") and not tenant.asked("F-outbox/messages")
    assert [(r["action"], r["message_id"], r["folder"], r["why"]) for r in _rows(out)] == [
        ("keep", "M-first", "Projects\\Apollo", "is the oldest copy"),
        ("remove", "M-again", "Projects\\Apollo", "would be moved to Deleted Items"),
    ]


def test_delete_moves_the_extra_copies_to_deleted_items(tmp_path: Path) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    out = tmp_path / "dedupe_manifest.csv"
    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True, detail=out)

    assert (result.extra, result.removed, result.failed) == (1, 1, 0)
    assert tenant.writes() == [f"POST /v1.0/users/{oid}/messages/M-again/move"]
    assert tenant.in_folder(oid, "F-apollo") == ["M-first"]
    assert "M-again~moved" in tenant.in_folder(oid, "F-deleted")
    assert tenant.in_folder(oid, "F-sent") == ["M-sent"]
    assert tenant.in_folder(oid, "F-inbox") == ["M-received"]
    assert _rows(out)[1]["action"] == "removed"

    # Run again: there is nothing left to find, in Deleted Items either.
    again = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True)
    assert (again.duplicated, again.extra) == (0, 0) and len(tenant.moved) == 1


def test_the_complete_copy_stays_whatever_the_migration_recorded(tmp_path: Path) -> None:
    cfg = _setup(tmp_path, [("adam@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    # An incomplete copy of an earlier run next to the complete one.
    tenant.message(oid, "M-part", created="2026-12-01T10:00:00Z", attachments=(2_500_000,))
    tenant.message(oid, "M-full", created="2026-12-09T10:00:00Z",
                   attachments=(2_500_000, 300, 310))
    # Delivered with its 7 MB attachment, and migrated with a note in its place.
    tenant.message(oid, "M-delivered", mime_id="<2@src>", attachments=(7_800_000,))
    tenant.message(oid, "M-migrated", mime_id="<2@src>", attachments=(290,))
    _state("adam@src", "SRC-2", "done", "M-migrated")
    out = tmp_path / "list.csv"

    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True, detail=out)
    assert (result.duplicated, result.removed) == (2, 2)
    assert tenant.in_folder(oid, "F-inbox") == ["M-delivered", "M-full"]
    kept = {r["message_id"]: r for r in _rows(out) if r["action"] == "keep"}
    assert kept["M-full"]["why"] == kept["M-delivered"]["why"] == dedupe.MOST_CONTENT
    assert kept["M-full"]["attachment_bytes"] == "2500610"
    assert {r["message_id"]: r["recorded"] for r in _rows(out)}["M-migrated"] == "yes"
    # One sizes-only listing for each copy; the model refuses any other shape.
    assert len(tenant.asked("/attachments")) == 4


def test_the_recorded_copy_stays_among_equal_ones(tmp_path: Path) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    _state("adam@src", "SRC-1", "done", "M-again")
    _state("adam@src", "SRC-0", "failed", "M-first")  # not a migrated copy
    dedupe.dedupe_mail(cfg, _gc(tenant), delete=True)
    assert tenant.in_folder(oid, "F-apollo") == ["M-again"]


def test_a_message_on_two_pages_of_a_listing_is_not_its_own_duplicate(tmp_path: Path) -> None:
    cfg = _setup(tmp_path, [("adam@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    for n in range(5):
        tenant.message(oid, f"M-{n}", mime_id=f"<{n}@src>")
    tenant.page, tenant.overlap = 2, True

    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True)
    assert len(tenant.asked("F-inbox/messages")) == 4  # paged, each page overlapping
    assert (result.messages, result.duplicated) == (5, 0)
    assert tenant.writes() == []


def test_a_copy_deleted_while_the_run_reads_is_not_counted(tmp_path: Path) -> None:
    cfg = _setup(tmp_path, [("adam@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.message(oid, "M-1", attachments=(10,))
    tenant.message(oid, "M-2", attachments=(10,))
    tenant.vanishing = {"M-2"}  # gone as soon as the folder was listed
    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True)
    assert (result.duplicated, result.extra) == (0, 0) and tenant.writes() == []


def test_a_refused_move_is_counted_and_the_run_goes_on(tmp_path: Path) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    tenant.message(oid, "M-b1", mime_id="<b@src>", created="2026-12-01T10:00:00Z")
    tenant.message(oid, "M-b2", mime_id="<b@src>", created="2026-12-02T10:00:00Z")
    tenant.refuse_moves = {"M-b2"}
    out = tmp_path / "list.csv"
    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True, detail=out)
    assert (result.extra, result.removed, result.failed) == (2, 1, 1)
    assert tenant.moved == [(oid, "M-again")]
    assert [r["action"] for r in _rows(out) if r["message_id"] == "M-b2"] == ["failed"]


def test_a_mailbox_that_cannot_be_read_does_not_stop_the_others(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    adam, bea = tenant.account(ADAM), tenant.account(BEA)
    tenant.unreadable = {adam}
    tenant.message(bea, "M-1")
    tenant.message(bea, "M-2")
    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True)
    assert (result.mailboxes, result.failed_accounts, result.removed) == (1, 1, 1)
    assert f"The mailbox of {ADAM} could not be read to the end" in caplog.text


def test_an_account_two_mappings_migrate_into_is_read_once(tmp_path: Path) -> None:
    cfg = _setup(tmp_path, [("adam@src", ADAM), ("archive@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.message(oid, "M-1", created="2026-12-01T10:00:00Z")
    tenant.message(oid, "M-2", created="2026-12-02T10:00:00Z")
    _state("archive@src", "SRC-1", "done", "M-2")  # recorded under the second mapping
    result = dedupe.dedupe_mail(cfg, _gc(tenant), delete=True)
    assert (result.mailboxes, result.removed) == (1, 1)
    assert len(tenant.asked("F-inbox/messages")) == 1
    assert tenant.in_folder(oid, "F-inbox") == ["M-2"]


def test_only_the_users_asked_for_are_read(tmp_path: Path) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    tenant.account(ADAM)
    bea = tenant.account(BEA)
    result = dedupe.dedupe_mail(cfg, _gc(tenant), [UserMapping(source_id="adam@src", dest_id=ADAM)])
    assert result.mailboxes == 1 and not tenant.asked(bea) and not tenant.asked(BEA)


# ── dedupe: the command ───────────────────────────────────────────────────── #


def test_dedupe_command_lists_then_moves(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    _setup(tmp_path)
    tenant = _Tenant()
    adam, bea = tenant.account(ADAM), tenant.account(BEA)
    for n in (1, 2, 3):
        tenant.message(adam, f"M-a{n}", created=f"2026-12-0{n}T10:00:00Z")
    tenant.message(bea, "M-b1", created="2026-12-01T10:00:00Z")
    tenant.message(bea, "M-b2", created="2026-12-02T10:00:00Z")
    tenant.message(bea, "M-b3", mime_id="<other@src>")
    out = tmp_path / "dedupe_manifest.csv"

    code, text = _command(tmp_path, monkeypatch, tenant, "dedupe", "--output", str(out))
    assert code == 0
    assert "Read 2 mailbox(es), 6 message(s): 2 message(s) are in the same folder" in text
    assert "more than once, as 3 extra copy(ies)." in text
    assert f"{ADAM}: 2 extra copy(ies) of 1 message(s)" in text
    assert "Nothing was changed. Run the command again with --delete" in text
    assert tenant.writes() == [] and len(_rows(out)) == 5

    code, text = _command(
        tmp_path, monkeypatch, tenant, "dedupe", "--output", str(out), "--delete"
    )
    assert code == 0 and "3 moved to Deleted Items." in text
    assert tenant.in_folder(adam, "F-inbox") == ["M-a1"]
    assert tenant.in_folder(bea, "F-inbox") == ["M-b1", "M-b3"]

    code, text = _command(
        tmp_path, monkeypatch, tenant, "dedupe", "--output", str(out), "--delete",
        "--user", "bea@src",
    )
    assert code == 0
    assert "Read 1 mailbox(es), 2 message(s): no message is in the same folder twice." in text


def test_dedupe_command_exits_1_when_something_was_left(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _setup(tmp_path)
    tenant = _Tenant()
    adam = tenant.account(ADAM)
    tenant.message(adam, "M-1", created="2026-12-01T10:00:00Z")
    tenant.message(adam, "M-2", created="2026-12-02T10:00:00Z")
    tenant.refuse_moves = {"M-2"}
    out = str(tmp_path / "list.csv")

    # bea's account does not exist in the tenant: reported, adam's is still read.
    code, text = _command(tmp_path, monkeypatch, tenant, "dedupe", "--output", out)
    assert code == 1 and "1 mailbox(es) were not found or could not be read" in text
    assert "1 extra copy(ies)" in text

    code, text = _command(tmp_path, monkeypatch, tenant, "dedupe", "--output", out, "--delete")
    assert code == 1 and "1 could not be moved" in text and "Traceback" not in text

    code, text = _command(
        tmp_path, monkeypatch, tenant, "dedupe", "--output", out, "--user", "nobody@src"
    )
    assert code == 1 and len(tenant.moved) == 0


# ── the list ──────────────────────────────────────────────────────────────── #


def test_a_subject_is_never_a_spreadsheet_formula() -> None:
    assert cell('=HYPERLINK("http://x","Invoice")') == "'=HYPERLINK(\"http://x\",\"Invoice\")"
    assert cell("-10% this week") == "'-10% this week"
    assert cell("Re: plain") == "Re: plain"
    assert cell(None) == "" and cell(2500610) == "2500610"
