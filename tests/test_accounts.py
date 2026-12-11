"""Accounts a mapping names are checked before that user's job starts.

A run over many users whose destination accounts are not there yet used to end
in one stack trace per user, and an account without a mailbox would have had
its whole source mailbox read and every message failed. What these tests pin:
each unusable account is one log line, the explanation is given once, the users
that are fine still run, and nothing is written for the ones that are not.
"""
from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path
from typing import Any

import httpx
import pytest

from migrator.auth.ms_auth import MSTokenProvider
from migrator.config import CLOUD_ENDPOINTS, Config
from migrator.context import JobContext
from migrator.microsoft import graph_client
from migrator.orchestrator import Orchestrator
from migrator.state.db import session_scope
from migrator.state.models import JobRun

Handler = Callable[[httpx.Request], httpx.Response]
SRC_HOST, DST_HOST = "graph.microsoft.com", "graph.microsoft.us"


class _Tokens:
    def __init__(self, cfg: Any) -> None:
        self.graph_base = f"{CLOUD_ENDPOINTS[cfg.cloud].graph}/v1.0"

    def get_token(self) -> str:
        return "tok"


def _error(status: int, code: str, message: str = "") -> httpx.Response:
    return httpx.Response(status, json={"error": {"code": code, "message": message}})


def _tenant(
    missing: tuple[str, ...] = (),
    no_mailbox: tuple[str, ...] = (),
    similar: dict[str, list[str]] | None = None,
    mailbox_error: httpx.Response | None = None,
) -> Handler:
    """One tenant's Graph: `missing` sign-in names 404, `no_mailbox` ones resolve
    but have no mailbox, `similar` maps a local part to the names that start with it."""

    def handle(req: httpx.Request) -> httpx.Response:
        path = req.url.path
        if path == "/v1.0/users":
            flt = req.url.params.get("$filter", "")
            local = flt.removeprefix("startswith(userPrincipalName,'").removesuffix("')")
            names = (similar or {}).get(local, [])
            return httpx.Response(200, json={"value": [{"userPrincipalName": n} for n in names]})
        if m := re.fullmatch(r"/v1\.0/users/([^/]+)", path):
            if m[1] in missing:
                return _error(404, "Request_ResourceNotFound", f"Resource '{m[1]}' does not exist.")
            return httpx.Response(200, json={"id": f"id-{m[1]}", "userPrincipalName": m[1]})
        if m := re.fullmatch(r"/v1\.0/users/id-([^/]+)/mailFolders", path):
            if mailbox_error is not None:
                return mailbox_error
            if m[1] in no_mailbox:
                return _error(404, "MailboxNotEnabledForRESTAPI", "The mailbox is inactive.")
            return httpx.Response(200, json={"value": [{"id": "inbox"}]})
        raise AssertionError(f"unexpected request {req.method} {req.url}")

    return handle


def _orchestrator(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    users: list[str],
    dest: Handler,
    source: Handler | None = None,
) -> tuple[Orchestrator, list[httpx.Request]]:
    """A real Orchestrator and real Graph clients over a fake transport. With a
    `source` handler the source is a Microsoft 365 tenant, otherwise IMAP."""
    seen: list[httpx.Request] = []

    def route(req: httpx.Request) -> httpx.Response:
        seen.append(req)
        if req.url.host == SRC_HOST:
            assert source is not None, "no source tenant in this test"
            return source(req)
        assert req.url.host == DST_HOST
        return dest(req)

    real_client = httpx.Client
    monkeypatch.setattr(
        graph_client.httpx, "Client",
        lambda **_kw: real_client(transport=httpx.MockTransport(route)),
    )
    monkeypatch.setattr(
        MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens(cfg))
    )
    src_block: dict[str, Any] = {"type": "imap", "host": "imap.example"}
    if source is not None:
        src_block = {
            "type": "microsoft365", "tenant_id": "src-tenant", "client_id": "c",
            "client_secret": "s",
        }
    cfg = Config.model_validate({
        "state_db": str(tmp_path / "state.db"),
        "log_file": None,
        "source": src_block,
        "destination": {
            "tenant_id": "dst-tenant", "client_id": "c", "client_secret": "s",
            "cloud": "gcc_high",
        },
        "users": [{"source_id": f"{u}@src", "dest_id": f"{u}@dst.us"} for u in users],
        # Keep the token buckets out of the way: nothing here is about pacing.
        "rate_limits": {
            "graph_requests_per_second": 1000,
            "graph_requests_per_mailbox_per_minute": 60000,
        },
    })
    return Orchestrator(cfg), seen


def _run(
    orch: Orchestrator,
    caplog: pytest.LogCaptureFixture,
    workload: str = "mail",
    mode: str = "full",
) -> tuple[int, list[str], list[Any]]:
    ran: list[str] = []

    def job(ctx: JobContext) -> None:
        ran.append(ctx.user.source_id)

    with caplog.at_level("ERROR"):
        failed = orch.run_workload(workload, job, mode=mode, max_workers=2)
    return failed, sorted(ran), list(caplog.records)


def _job_runs() -> dict[str, str]:
    with session_scope() as s:
        return {r.user_email: r.status for r in s.query(JobRun)}


# ── destination account not in the tenant ────────────────────────────────────


def test_missing_destination_accounts_are_one_line_each_and_explained_once(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    dest = _tenant(
        missing=("alice@dst.us", "bob@dst.us"), similar={"alice": ["alice.a@dst.us"]}
    )
    orch, seen = _orchestrator(tmp_path, monkeypatch, ["alice", "bob", "carol"], dest)
    failed, ran, records = _run(orch, caplog)

    assert failed == 2  # counted as failed runs, so the CLI exits 1
    assert ran == ["carol@src"]  # the account that is there still migrates
    messages = [r.getMessage() for r in records]
    assert (
        "Skipped mail for alice@src — destination: no user 'alice@dst.us'. "
        "Similar sign-in names there: alice.a@dst.us." in messages
    )
    assert "Skipped mail for bob@src — destination: no user 'bob@dst.us'." in messages
    explained = [m for m in messages if "user(s) skipped for mail" in m]
    assert len(explained) == 1
    assert explained[0].startswith(
        "2 of 3 user(s) skipped for mail. Destination tenant dst-tenant (gcc_high cloud, "
        "https://graph.microsoft.us/v1.0): users[].dest_id must be the account's sign-in name"
    )
    assert len(messages) == 3 and all(r.exc_info is None for r in records)  # no tracebacks
    assert _job_runs() == {"alice@src": "failed", "bob@src": "failed", "carol@src": "done"}
    # The tenant's users are only ever searched by the name that was not found.
    assert all("$filter" in r.url.params for r in seen if r.url.path == "/v1.0/users")
    assert all(r.method == "GET" for r in seen)


# ── destination account exists but has no mailbox ────────────────────────────


def test_account_without_a_mailbox_is_skipped_before_its_job_starts(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    dest = _tenant(no_mailbox=("dave@dst.us",))
    orch, _ = _orchestrator(tmp_path, monkeypatch, ["dave", "erin"], dest)
    failed, ran, records = _run(orch, caplog)

    assert failed == 1 and ran == ["erin@src"]
    messages = [r.getMessage() for r in records]
    assert (
        "Skipped mail for dave@src — destination: 'dave@dst.us' has no mailbox "
        "(Graph answered 404 MailboxNotEnabledForRESTAPI)." in messages
    )
    assert any(
        m.startswith("1 of 2 user(s) skipped for mail. Destination tenant dst-tenant")
        and "assign the account a license" in m
        for m in messages
    )
    assert all(r.exc_info is None for r in records)


@pytest.mark.parametrize("workload", ["contacts", "calendar"])
def test_contacts_and_calendar_need_the_mailbox_too(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture,
    workload: str,
) -> None:
    orch, _ = _orchestrator(tmp_path, monkeypatch, ["dave"], _tenant(no_mailbox=("dave@dst.us",)))
    failed, ran, _ = _run(orch, caplog, workload=workload)
    assert failed == 1 and ran == []


def test_files_do_not_need_a_mailbox(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    orch, seen = _orchestrator(
        tmp_path, monkeypatch, ["dave"], _tenant(no_mailbox=("dave@dst.us",))
    )
    failed, ran, records = _run(orch, caplog, workload="files")
    assert failed == 0 and ran == ["dave@src"] and records == []
    assert [r.url.path for r in seen] == ["/v1.0/users/dave@dst.us"]  # no mailbox probe


def test_another_error_on_the_mailbox_probe_is_not_called_a_missing_mailbox(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    denied = _error(403, "ErrorAccessDenied", "Access is denied.")
    orch, _ = _orchestrator(tmp_path, monkeypatch, ["dave"], _tenant(mailbox_error=denied))
    failed, ran, records = _run(orch, caplog)
    assert failed == 1 and ran == []
    messages = [r.getMessage() for r in records]
    assert not any("skipped" in m.lower() for m in messages)
    assert "Failed mail for dave@src" in messages  # the ordinary failure path, with its trace


# ── modes and sources ────────────────────────────────────────────────────────


def test_whatif_never_contacts_the_destination(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    orch, seen = _orchestrator(
        tmp_path, monkeypatch, ["alice"], _tenant(missing=("alice@dst.us",))
    )
    failed, ran, _ = _run(orch, caplog, mode="whatif")
    assert failed == 0 and ran == ["alice@src"] and seen == []


def test_missing_source_account_is_reported_and_the_destination_left_alone(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    orch, seen = _orchestrator(
        tmp_path, monkeypatch, ["alice"], _tenant(), source=_tenant(missing=("alice@src",))
    )
    failed, ran, records = _run(orch, caplog)

    assert failed == 1 and ran == []
    messages = [r.getMessage() for r in records]
    assert "Skipped mail for alice@src — source: no user 'alice@src'." in messages
    assert any(
        m.startswith(
            "1 of 1 user(s) skipped for mail. Source tenant src-tenant (global cloud, "
            "https://graph.microsoft.com/v1.0): users[].source_id must be"
        )
        for m in messages
    )
    assert {r.url.host for r in seen} == {SRC_HOST}
    assert all(r.method == "GET" for r in seen)  # the source is only ever read


def test_source_check_is_the_lookup_the_connector_would_have_made(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    orch, seen = _orchestrator(tmp_path, monkeypatch, ["alice"], _tenant(), source=_tenant())
    ids: list[str] = []

    def job(ctx: JobContext) -> None:
        ids.append(ctx.source._uid(ctx.user))  # type: ignore[attr-defined]

    assert orch.run_workload("mail", job, mode="full", max_workers=1) == 0
    assert ids == ["id-alice@src"]
    lookups = [r for r in seen if r.url.host == SRC_HOST and r.url.path.endswith("alice@src")]
    assert len(lookups) == 1
