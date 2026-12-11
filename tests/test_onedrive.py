"""Asking SharePoint to create a destination account's OneDrive.

With app-only auth, `GET /users/{id}/drive` only reports a missing OneDrive; the
request that creates one goes to the tenant's SharePoint admin site, with a
token for that site. These tests pin the request (address per cloud, token
audience, body), that the SharePoint token is never sent anywhere else, that a
refusal is an answer rather than an error, and — through a real `Orchestrator`
and the real files job — that a run requests the drive only for the accounts
that lack one and reports the ones it could not help in one line each.

The last part is `migrator provision-onedrive`: every account without a
OneDrive requested in one go ahead of the files run, the wait for them, and
what the command reports and exits with.
"""
from __future__ import annotations

import json
import re
from collections import Counter
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import Any

import httpx
import pytest
import yaml
from typer.testing import CliRunner

from migrator.auth.ms_auth import MSTokenProvider, TokenError
from migrator.cli import app
from migrator.config import Config, UserMapping
from migrator.connectors.base import BaseSource, SourceFile
from migrator.microsoft import graph_client
from migrator.microsoft.graph_client import GraphClient
from migrator.microsoft.onedrive import (
    OneDriveRequestRefused,
    request_onedrive,
    request_onedrives,
)
from migrator.orchestrator import OneDrivesProvisioned, Orchestrator
from migrator.state.db import session_scope
from migrator.state.models import JobRun
from migrator.workloads.files_job import run_files

Handler = Callable[[httpx.Request], httpx.Response]
GRAPH = "graph.microsoft.com"
ADMIN = "contoso-admin.sharepoint.com"
ENQUEUE = "/_api/SP.UserProfiles.ProfileLoader.GetProfileLoader/CreatePersonalSiteEnqueueBulk"
ACCESS_DENIED = {
    "odata.error": {
        "code": "-2147024891, System.UnauthorizedAccessException",
        "message": {"lang": "en-US", "value": "Access denied."},
    }
}
MYSITE_404 = {"error": {"code": "ResourceNotFound", "message": "User's mysite not found."}}


class _Tokens:
    """Graph tokens and tokens for another resource are told apart by value."""

    graph_base = f"https://{GRAPH}/v1.0"

    def __init__(self, refuse_other: bool = False) -> None:
        self.refuse_other = refuse_other
        self.asked: list[str] = []  # the non-Graph scopes a token was asked for

    def get_token(self, scope: str | None = None) -> str:
        if scope is None:
            return "graph-tok"
        self.asked.append(scope)
        if self.refuse_other:
            raise TokenError("Failed to acquire MS token: AADSTS500011 resource not found")
        return f"tok:{scope}"


def _route(monkeypatch: pytest.MonkeyPatch, handler: Handler) -> list[httpx.Request]:
    """Every client a GraphClient builds (also after a retry's redial) talks to
    `handler`; returns the list the requests are recorded in."""
    seen: list[httpx.Request] = []

    def record(req: httpx.Request) -> httpx.Response:
        seen.append(req)
        return handler(req)

    real_client = httpx.Client
    monkeypatch.setattr(
        graph_client.httpx, "Client",
        lambda **_kw: real_client(transport=httpx.MockTransport(record)),
    )
    monkeypatch.setattr("tenacity.nap.time.sleep", lambda _s: None)
    return seen


def _tenant(
    web_url: str = "https://contoso.sharepoint.com",
    root: httpx.Response | None = None,
    sharepoint: httpx.Response | Exception | None = None,
) -> Handler:
    def handle(req: httpx.Request) -> httpx.Response:
        if req.url.host == GRAPH:
            assert req.url.path == "/v1.0/sites/root"
            return root or httpx.Response(200, json={"webUrl": web_url})
        if isinstance(sharepoint, Exception):
            raise sharepoint
        return sharepoint or httpx.Response(200, json={"odata.null": True})

    return handle


# ── the request ──────────────────────────────────────────────────────────────


def test_the_request_goes_to_the_admin_site_with_a_token_for_that_site(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    seen = _route(monkeypatch, _tenant())
    tokens = _Tokens()
    assert request_onedrive(GraphClient(tokens), "alice@contoso.com") == ADMIN  # type: ignore[arg-type]

    lookup, request = seen
    assert (lookup.method, lookup.url.host, lookup.url.path) == ("GET", GRAPH, "/v1.0/sites/root")
    assert lookup.headers["Authorization"] == "Bearer graph-tok"
    assert (request.method, str(request.url)) == ("POST", f"https://{ADMIN}{ENQUEUE}")
    assert json.loads(request.content) == {"emailIDs": ["alice@contoso.com"]}
    # A token whose audience is the admin site — Graph's is worthless there.
    assert tokens.asked == [f"https://{ADMIN}/.default"]
    assert request.headers["Authorization"] == f"Bearer tok:https://{ADMIN}/.default"
    assert request.headers["Accept"] == "application/json;odata=nometadata"
    assert request.headers["Content-Type"] == "application/json;odata=nometadata"


@pytest.mark.parametrize(
    ("web_url", "admin"),
    [
        ("https://contoso.sharepoint.us", "contoso-admin.sharepoint.us"),  # GCC High
        ("https://contoso.sharepoint-mil.us/", "contoso-admin.sharepoint-mil.us"),  # DoD
        ("https://contoso.sharepoint.cn", "contoso-admin.sharepoint.cn"),  # 21Vianet
    ],
)
def test_the_admin_site_follows_the_tenants_own_sharepoint_address(
    monkeypatch: pytest.MonkeyPatch, web_url: str, admin: str
) -> None:
    seen = _route(monkeypatch, _tenant(web_url=web_url))
    assert request_onedrive(GraphClient(_Tokens()), "a@contoso.us") == admin  # type: ignore[arg-type]
    assert seen[-1].url.host == admin
    assert seen[-1].headers["Authorization"] == f"Bearer tok:https://{admin}/.default"


@pytest.mark.parametrize("web_url", ["https://intranet.example.com", ""])
def test_no_token_is_asked_for_or_sent_when_the_root_site_is_not_sharepoint(
    monkeypatch: pytest.MonkeyPatch, web_url: str
) -> None:
    seen = _route(monkeypatch, _tenant(web_url=web_url))
    tokens = _Tokens()
    with pytest.raises(OneDriveRequestRefused, match="no SharePoint address"):
        request_onedrive(GraphClient(tokens), "alice@contoso.com")  # type: ignore[arg-type]
    assert [r.url.host for r in seen] == [GRAPH] and tokens.asked == []


# ── refusals are answers ─────────────────────────────────────────────────────


@pytest.mark.parametrize(
    ("answer", "reason"),
    [
        # The app lacks the SharePoint permissions (or the tenant refuses app-only).
        (httpx.Response(403, json=ACCESS_DENIED), "answered 403: Access denied."),
        # A token obtained with a client secret instead of a certificate.
        (
            httpx.Response(401, json={"error_description": "Unsupported app only token."}),
            "answered 401: Unsupported app only token.",
        ),
        (
            httpx.Response(401, headers={"x-ms-diagnostics": '3000006;reason="Token rejected"'}),
            'answered 401: 3000006;reason="Token rejected"',
        ),
        (httpx.Response(403), "answered 403: no reason given"),
    ],
)
def test_a_refusal_by_sharepoint_is_reported_with_its_reason_and_not_logged_as_an_error(
    monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture,
    answer: httpx.Response, reason: str,
) -> None:
    _route(monkeypatch, _tenant(sharepoint=answer))
    with caplog.at_level("ERROR"), pytest.raises(OneDriveRequestRefused) as err:
        request_onedrive(GraphClient(_Tokens()), "alice@contoso.com")  # type: ignore[arg-type]
    assert str(err.value) == f"{ADMIN} {reason}"
    assert caplog.records == []


def test_an_app_that_cannot_read_the_root_site_never_reaches_sharepoint(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    denied = httpx.Response(403, json={"error": {"code": "accessDenied", "message": "No."}})
    seen = _route(monkeypatch, _tenant(root=denied))
    with pytest.raises(OneDriveRequestRefused, match=r"Graph answered 403 to GET /sites/root"):
        request_onedrive(GraphClient(_Tokens()), "alice@contoso.com")  # type: ignore[arg-type]
    assert [r.url.host for r in seen] == [GRAPH]


def test_a_refused_sharepoint_token_is_a_refusal_too(monkeypatch: pytest.MonkeyPatch) -> None:
    seen = _route(monkeypatch, _tenant())
    with pytest.raises(OneDriveRequestRefused, match=f"no token for {ADMIN}"):
        request_onedrive(GraphClient(_Tokens(refuse_other=True)), "a@contoso.com")  # type: ignore[arg-type]
    assert [r.url.host for r in seen] == [GRAPH]


def test_an_unreachable_admin_site_is_a_refusal_too(monkeypatch: pytest.MonkeyPatch) -> None:
    _route(monkeypatch, _tenant(sharepoint=httpx.ConnectError("no route to host")))
    with pytest.raises(OneDriveRequestRefused, match=f"{ADMIN} could not be reached"):
        request_onedrive(GraphClient(_Tokens()), "alice@contoso.com")  # type: ignore[arg-type]


# ── a files run, through the orchestrator and the real job ───────────────────


class _NoFiles(BaseSource):
    capabilities = {"files"}

    def iter_files(self, user: UserMapping, since: str | None) -> Iterator[SourceFile]:
        return iter(())


class _Destination:
    """Graph and the SharePoint admin site of one destination tenant.

    The accounts in `no_drive` (sign-in names) have no OneDrive. One that
    SharePoint was asked to create comes online after two more checks — unless
    it is in `drops`, the accounts SharePoint accepts a request for and then
    never creates (no licence). With `refuse`, SharePoint turns every request
    down. `upn` maps a `dest_id` that is not a sign-in name (an object id) to
    the account's sign-in name; the names in `absent` are not in the tenant."""

    def __init__(
        self,
        no_drive: set[str],
        refuse: bool = False,
        upn: dict[str, str] | None = None,
        drops: set[str] | None = None,
        absent: set[str] | None = None,
    ) -> None:
        self.no_drive = no_drive
        self.refuse = refuse
        self.upn = upn or {}
        self.drops = drops or set()
        self.absent = absent or set()
        self.requested: list[str] = []
        self.checks_since_request: Counter[str] = Counter()

    def __call__(self, req: httpx.Request) -> httpx.Response:
        path = req.url.path
        if req.url.host == ADMIN:
            assert path == ENQUEUE
            assert req.headers["Authorization"] == f"Bearer tok:https://{ADMIN}/.default"
            if self.refuse:
                return httpx.Response(403, json=ACCESS_DENIED)
            self.requested += json.loads(req.content)["emailIDs"]
            return httpx.Response(200, json={"odata.null": True})
        assert req.url.host == GRAPH and req.headers["Authorization"] == "Bearer graph-tok"
        if path == "/v1.0/sites/root":
            return httpx.Response(200, json={"webUrl": "https://contoso.sharepoint.com"})
        if path == "/v1.0/users":  # the "similar sign-in names" search
            return httpx.Response(200, json={"value": []})
        if m := re.fullmatch(r"/v1\.0/users/([^/]+)", path):
            name = self.upn.get(m[1], m[1])
            if name in self.absent:
                return httpx.Response(
                    404, json={"error": {"code": "Request_ResourceNotFound", "message": "no"}}
                )
            return httpx.Response(200, json={"id": f"id-{name}", "userPrincipalName": name})
        if m := re.fullmatch(r"/v1\.0/users/id-([^/]+)/drive", path):
            name = m[1]
            if name in self.no_drive:
                if name in self.requested and name not in self.drops:
                    self.checks_since_request[name] += 1
                if self.checks_since_request[name] < 2:
                    return httpx.Response(404, json=MYSITE_404)
            return httpx.Response(200, json={"id": f"drive-{name}"})
        raise AssertionError(f"unexpected request {req.method} {req.url}")


def _config_dict(
    tmp_path: Path, dest_ids: dict[str, str], shared: tuple[str, ...] = ()
) -> dict[str, Any]:
    return {
        "state_db": str(tmp_path / "state.db"),
        "log_file": None,
        "source": {"type": "imap", "host": "imap.example"},
        "destination": {"tenant_id": "dst-tenant", "client_id": "c", "client_secret": "s"},
        "users": [
            {
                "source_id": f"{u}@src", "dest_id": d,
                "mailbox_type": "shared" if u in shared else "user",
            }
            for u, d in dest_ids.items()
        ],
        "rate_limits": {
            "graph_requests_per_second": 1000,
            "graph_requests_per_mailbox_per_minute": 60000,
        },
    }


def _orchestrator(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    dest_ids: dict[str, str],
    dest: Handler,
    shared: tuple[str, ...] = (),
) -> tuple[Orchestrator, list[httpx.Request]]:
    seen = _route(monkeypatch, dest)
    monkeypatch.setattr("migrator.microsoft.files.time.sleep", lambda _s: None)
    monkeypatch.setattr(MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens()))
    monkeypatch.setattr(Orchestrator, "_build_source", lambda self: _NoFiles())
    cfg = Config.model_validate(_config_dict(tmp_path, dest_ids, shared))
    return Orchestrator(cfg), seen


def _job_runs() -> dict[str, str]:
    with session_scope() as s:
        return {r.user_email: r.status for r in s.query(JobRun)}


def test_a_files_run_requests_the_onedrive_only_for_the_account_that_lacks_one(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(
        no_drive={"bob@contoso.com"}, upn={"0b0b-object-id": "bob@contoso.com"}
    )
    orch, seen = _orchestrator(
        tmp_path, monkeypatch,
        {"alice": "alice@contoso.com", "bob": "0b0b-object-id"}, dest,
    )
    assert orch.run_workload("files", run_files, mode="full", max_workers=2) == 0

    # By sign-in name, though the mapping names the account by object id.
    assert dest.requested == ["bob@contoso.com"]
    assert _job_runs() == {"alice@src": "done", "bob@src": "done"}
    assert len([r for r in seen if r.url.host == ADMIN]) == 1
    assert len([r for r in seen if r.url.path == "/v1.0/sites/root"]) == 1


def test_accounts_whose_onedrive_could_not_be_requested_are_one_line_each(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    dest = _Destination(no_drive={"bob@contoso.com", "carol@contoso.com"}, refuse=True)
    orch, _ = _orchestrator(
        tmp_path, monkeypatch,
        {n: f"{n}@contoso.com" for n in ("alice", "bob", "carol")}, dest,
    )
    with caplog.at_level("ERROR"):
        failed = orch.run_workload("files", run_files, mode="full", max_workers=2)

    assert failed == 2  # counted as failed runs, so the CLI exits 1
    assert _job_runs() == {"alice@src": "done", "bob@src": "failed", "carol@src": "failed"}
    messages = sorted(r.getMessage() for r in caplog.records)
    assert messages[1:] == [
        "Skipped files for bob@src — destination: 'bob@contoso.com' has no OneDrive.",
        "Skipped files for carol@src — destination: 'carol@contoso.com' has no OneDrive.",
    ]
    assert messages[0].startswith(
        "2 of 3 user(s) skipped for files. Destination tenant dst-tenant (global cloud, "
        f"https://{GRAPH}/v1.0): The tool could not request one: {ADMIN} answered 403: "
        "Access denied. To let it, the destination app needs the SharePoint (not Graph) "
        "application permissions Sites.FullControl.All and User.ReadWrite.All"
    )
    assert all(r.exc_info is None for r in caplog.records)  # no tracebacks


# ── every missing OneDrive in one go (`migrator provision-onedrive`) ─────────

BOB, CAROL = "bob@contoso.com", "carol@contoso.com"


def _sleeps(monkeypatch: pytest.MonkeyPatch) -> list[float]:
    """The waits between checks, recorded instead of slept."""
    slept: list[float] = []
    monkeypatch.setattr("migrator.microsoft.onedrive.time.sleep", slept.append)
    return slept


def _requests_to_sharepoint(seen: list[httpx.Request]) -> list[list[str]]:
    return [json.loads(r.content)["emailIDs"] for r in seen if r.url.host == ADMIN]


def test_many_accounts_go_out_two_hundred_to_a_request(monkeypatch: pytest.MonkeyPatch) -> None:
    seen = _route(monkeypatch, _tenant())
    tokens = _Tokens()
    names = [f"user{i}@contoso.com" for i in range(450)]
    assert request_onedrives(GraphClient(tokens), names) == ADMIN  # type: ignore[arg-type]

    batches = _requests_to_sharepoint(seen)
    assert [len(b) for b in batches] == [200, 200, 50]
    assert [name for batch in batches for name in batch] == names
    # The admin site is looked up, and its token asked for, once.
    assert len([r for r in seen if r.url.host == GRAPH]) == 1 and len(tokens.asked) == 1


def test_a_refusal_part_way_says_how_many_accounts_were_taken(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    answers = iter([httpx.Response(200, json={}), httpx.Response(403, json=ACCESS_DENIED)])

    def handle(req: httpx.Request) -> httpx.Response:
        if req.url.host == GRAPH:
            return httpx.Response(200, json={"webUrl": "https://contoso.sharepoint.com"})
        return next(answers)

    _route(monkeypatch, handle)
    with pytest.raises(OneDriveRequestRefused) as err:
        request_onedrives(GraphClient(_Tokens()), [f"u{i}@contoso.com" for i in range(250)])  # type: ignore[arg-type]
    assert str(err.value) == (
        f"{ADMIN} answered 403: Access denied. "
        "(after the first 200 of 250 accounts were accepted)"
    )


def test_every_account_without_a_onedrive_is_requested_at_once_and_waited_for(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB, CAROL}, upn={"0b0b-object-id": BOB})
    orch, seen = _orchestrator(
        tmp_path, monkeypatch,
        {
            "alice": "alice@contoso.com", "bob": "0b0b-object-id", "carol": CAROL,
            "team": "team@contoso.com",
        },
        dest, shared=("team",),
    )
    slept = _sleeps(monkeypatch)

    result = orch.provision_onedrives()

    assert result == OneDrivesProvisioned(existing=1, requested=2, shared=1)
    # One request for both, by sign-in name though bob is mapped by object id.
    assert _requests_to_sharepoint(seen) == [[BOB, CAROL]]
    assert slept == [30, 30]  # checked every 30 s until the last one was online
    # A shared mailbox has no OneDrive to create: it is not even looked up.
    assert not any("team@contoso.com" in r.url.path for r in seen)
    assert _job_runs() == {}  # not a run: nothing is recorded


def test_a_tenant_where_everyone_has_a_onedrive_is_only_looked_at(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    orch, seen = _orchestrator(
        tmp_path, monkeypatch,
        {"alice": "alice@contoso.com", "bob": BOB}, _Destination(no_drive=set()),
    )
    assert orch.provision_onedrives() == OneDrivesProvisioned(existing=2)
    assert {(r.method, r.url.host) for r in seen} == {("GET", GRAPH)}
    assert not any(r.url.path == "/v1.0/sites/root" for r in seen)


def test_a_onedrive_that_is_not_online_when_the_wait_ends_is_named(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    dest = _Destination(no_drive={BOB, CAROL}, drops={CAROL})  # carol has no licence
    orch, _ = _orchestrator(tmp_path, monkeypatch, {"bob": BOB, "carol": CAROL}, dest)
    slept = _sleeps(monkeypatch)

    with caplog.at_level("WARNING"):
        result = orch.provision_onedrives(wait_seconds=100)

    assert (result.requested, result.missing) == (2, [CAROL])
    assert slept == [30, 30, 30, 10]  # the last check falls on the end of the wait
    assert [r.getMessage() for r in caplog.records] == [f"Still no OneDrive for {CAROL}"]


def test_without_a_wait_the_onedrives_are_requested_and_left_to_sharepoint(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    dest = _Destination(no_drive={BOB})
    orch, seen = _orchestrator(tmp_path, monkeypatch, {"bob": BOB}, dest)
    slept = _sleeps(monkeypatch)

    with caplog.at_level("WARNING"):
        result = orch.provision_onedrives(wait_seconds=0)

    assert (result.requested, result.missing) == (1, [BOB])
    assert dest.requested == [BOB] and slept == [] and caplog.records == []
    assert seen[-1].url.host == ADMIN  # nothing is checked after the request


def test_a_refused_request_is_reported_and_not_waited_for(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB, CAROL}, refuse=True)
    orch, _ = _orchestrator(
        tmp_path, monkeypatch, {"alice": "alice@contoso.com", "carol": CAROL, "bob": BOB}, dest
    )
    slept = _sleeps(monkeypatch)

    result = orch.provision_onedrives()

    assert result == OneDrivesProvisioned(
        existing=1, refused=f"{ADMIN} answered 403: Access denied", missing=[BOB, CAROL]
    )
    assert slept == []


def test_an_account_that_is_not_in_the_tenant_is_one_line_and_the_rest_are_requested(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    dest = _Destination(no_drive={BOB}, absent={"ghost@contoso.com"})
    orch, _ = _orchestrator(
        tmp_path, monkeypatch, {"ghost": "ghost@contoso.com", "bob": BOB}, dest
    )
    _sleeps(monkeypatch)

    with caplog.at_level("ERROR"):
        result = orch.provision_onedrives()

    assert result == OneDrivesProvisioned(requested=1, failed=1)
    assert dest.requested == [BOB]
    first, explained = (r.getMessage() for r in caplog.records)
    assert first == "No OneDrive requested — destination: no user 'ghost@contoso.com'."
    assert explained.startswith("1 of 2 account(s) not found. Destination tenant dst-tenant")
    assert all(r.exc_info is None for r in caplog.records)


def test_two_mappings_into_one_account_request_its_onedrive_once(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB})
    orch, _ = _orchestrator(tmp_path, monkeypatch, {"bob": BOB, "robert": BOB}, dest)
    _sleeps(monkeypatch)
    assert orch.provision_onedrives() == OneDrivesProvisioned(requested=1)
    assert dest.requested == [BOB]


def test_only_the_named_users_are_provisioned(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB, CAROL})
    orch, _ = _orchestrator(tmp_path, monkeypatch, {"bob": BOB, "carol": CAROL}, dest)
    _sleeps(monkeypatch)
    assert orch.provision_onedrives([orch.config.users[1]]).requested == 1
    assert dest.requested == [CAROL]


def _command(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, dest: Handler, *args: str
) -> tuple[int, str]:
    """`migrator provision-onedrive` for alice, bob and carol; exit code and output."""
    _route(monkeypatch, dest)
    _sleeps(monkeypatch)
    monkeypatch.setattr(MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens()))
    config = tmp_path / "config.yaml"
    users = {"alice": "alice@contoso.com", "bob": BOB, "carol": CAROL}
    config.write_text(yaml.safe_dump(_config_dict(tmp_path, users)), encoding="utf-8")
    result = CliRunner().invoke(
        app, ["provision-onedrive", "--config", str(config), *args], env={"COLUMNS": "250"}
    )
    return result.exit_code, " ".join(result.output.split())


def test_the_command_exits_0_once_every_account_has_a_onedrive(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB, CAROL})
    code, out = _command(tmp_path, monkeypatch, dest)
    assert code == 0
    assert "1 account(s) already have a OneDrive." in out
    assert "Asked SharePoint to create 2: all of them are online." in out

    # Run again, as the check: nothing is left to request.
    requested = list(dest.requested)
    code, out = _command(tmp_path, monkeypatch, dest)
    assert code == 0 and "3 account(s) already have a OneDrive." in out
    assert dest.requested == requested


def test_the_command_exits_1_and_names_the_onedrives_that_did_not_come_online(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB, CAROL}, drops={CAROL})
    code, out = _command(tmp_path, monkeypatch, dest, "--wait", "1")
    assert code == 1
    assert f"Asked SharePoint to create 2: 1 online, 1 not after 1 min ({CAROL})." in out
    assert "run this command again to check" in out


def test_the_command_exits_0_when_told_not_to_wait(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _command(tmp_path, monkeypatch, _Destination(no_drive={BOB}), "--wait", "0")
    assert code == 0
    assert "Asked SharePoint to create 1. It does that in the background" in out


def test_the_command_exits_1_and_says_what_to_grant_when_sharepoint_refuses(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive={BOB, CAROL}, refuse=True)
    code, out = _command(tmp_path, monkeypatch, dest)
    assert code == 1
    assert (
        "2 account(s) have none, and SharePoint did not take the request to create them: "
        f"{ADMIN} answered 403: Access denied. To let the tool request them, the destination "
        "app needs the SharePoint (not Graph) application permissions Sites.FullControl.All"
    ) in out
    assert "Request-SPOPersonalSite" in out and f"Without one: {BOB}, {CAROL}." in out


def test_the_command_reports_an_app_that_may_not_read_drives_in_one_line(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    dest = _Destination(no_drive=set())

    def no_files_permission(req: httpx.Request) -> httpx.Response:
        if req.url.path.endswith("/drive"):
            return httpx.Response(
                403, json={"error": {"code": "accessDenied", "message": "Access denied"}}
            )
        return dest(req)

    code, out = _command(tmp_path, monkeypatch, no_files_permission)
    assert code == 1
    assert "Graph answered 403 accessDenied to GET" in out and "/drive" in out
    assert "lacks an application permission" in out and "Traceback" not in out
