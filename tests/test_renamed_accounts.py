"""An account renamed between two passes carries on from its earlier state.

A domain cutover moves the domain from the source tenant to the destination, so
every account gets a new sign-in name on both sides and the config is edited to
match. State is filed under the mapping's `source_id`: without a link, the
renamed mapping would have no cursor (a delta refuses) and no record of what
was migrated (a full pass imports it all again).

These tests run a real `Orchestrator` over both tenants' directories (real
`GraphClient`s and, for the source, the real `M365Source` account lookup) with a
job that uses state exactly as the workload jobs do. They pin: the link given
in the config, the account recognised by its directory id with no link at all,
the cases where state must *not* be taken over, and the state store underneath.
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Any

import httpx
import pytest
import yaml
from pydantic import ValidationError
from sqlalchemy import select, update
from typer.testing import CliRunner

from migrator.auth.ms_auth import MSTokenProvider
from migrator.cli import app
from migrator.config import CLOUD_ENDPOINTS, Config, UserMapping
from migrator.configgen import parse_mapping_csv
from migrator.context import JobContext
from migrator.microsoft import graph_client
from migrator.orchestrator import AccountsRecorded, Orchestrator
from migrator.state.db import (
    StateConflict,
    count_failed_items_since,
    get_cursor,
    init_db,
    is_done,
    rename_user,
    save_cursor,
    session_scope,
    state_key,
    upsert_folder,
    upsert_item,
)
from migrator.state.models import AccountLink, FolderMap, ItemMap, JobRun, SyncCursor
from migrator.transform.identities import IdentityMap
from migrator.workloads.cursors import delta_since

SRC_HOST, DST_HOST = "graph.microsoft.com", "graph.microsoft.us"

# The same person before and after the cutover: the domain moves to the
# destination tenant, so the old source name becomes the new destination name.
OLD_SRC, NEW_SRC = "alice@contoso.com", "alice@contoso-old.onmicrosoft.com"
OLD_DST, NEW_DST = "alice@contoso-new.onmicrosoft.us", "alice@contoso.com"


class _Tokens:
    def __init__(self, cfg: Any) -> None:
        self.graph_base = f"{CLOUD_ENDPOINTS[cfg.cloud].graph}/v1.0"

    def get_token(self, scope: str | None = None) -> str:
        return "tok"


class _Directory:
    """One tenant's accounts: sign-in name -> object id. `rename` is what the
    cutover does to an account: a new name, the same object."""

    def __init__(self, accounts: dict[str, str]) -> None:
        self.accounts = dict(accounts)
        self.asked: list[str] = []  # the path of every request, in order

    def rename(self, old: str, new: str) -> None:
        self.accounts[new] = self.accounts.pop(old)

    def __call__(self, req: httpx.Request) -> httpx.Response:
        path = req.url.path
        assert req.method == "GET"
        self.asked.append(path)
        if path == "/v1.0/users":  # the "similar sign-in names" search
            return httpx.Response(200, json={"value": []})
        if m := re.fullmatch(r"/v1\.0/users/([^/]+)", path):
            if m[1] not in self.accounts:
                return httpx.Response(
                    404, json={"error": {"code": "Request_ResourceNotFound", "message": "no"}}
                )
            return httpx.Response(
                200, json={"id": self.accounts[m[1]], "userPrincipalName": m[1]}
            )
        if re.fullmatch(r"/v1\.0/users/[^/]+/mailFolders", path):
            return httpx.Response(200, json={"value": [{"id": "inbox"}]})
        raise AssertionError(f"unexpected request {req.method} {req.url}")


class _Mailbox:
    """A source mailbox, and what every workload job does with state over one:
    start from the stored cursor, skip what is recorded as done, import the
    rest, move the cursor."""

    def __init__(self, *messages: str) -> None:
        self.messages = list(messages)
        self.imported: list[tuple[str, str]] = []  # (the name it ran under, message)

    def job(self, ctx: JobContext) -> None:
        who = ctx.user.source_id
        delta_since(ctx, "mail", "mail", "mail")  # a delta without a cursor refuses here
        for message in self.messages:
            with session_scope() as s:
                if is_done(s, who, "mail", message):
                    continue
                upsert_item(s, who, "mail", message, dest_id=f"dest-{message}", status="done")
            self.imported.append((who, message))
        with session_scope() as s:
            save_cursor(s, who, "mail", f"after-{len(self.messages)}")


def _config(tmp_path: Path, users: list[dict[str, str]], m365_source: bool = True) -> Config:
    source: dict[str, Any] = {"type": "imap", "host": "imap.example"}
    if m365_source:
        source = {
            "type": "microsoft365", "tenant_id": "src-tenant", "client_id": "c",
            "client_secret": "s",
        }
    return Config.model_validate({
        "state_db": str(tmp_path / "state.db"),
        "log_file": None,
        "source": source,
        "destination": {
            "tenant_id": "dst-tenant", "client_id": "c", "client_secret": "s",
            "cloud": "gcc_high",
        },
        "users": users,
        "rate_limits": {
            "graph_requests_per_second": 1000,
            "graph_requests_per_mailbox_per_minute": 60000,
        },
    })


def _route(
    monkeypatch: pytest.MonkeyPatch, src: _Directory | None, dst: _Directory
) -> None:
    """Every Graph client talks to these two directories instead of the network."""

    def route(req: httpx.Request) -> httpx.Response:
        if req.url.host == SRC_HOST:
            assert src is not None
            return src(req)
        assert req.url.host == DST_HOST
        return dst(req)

    real_client = httpx.Client
    monkeypatch.setattr(
        graph_client.httpx, "Client",
        lambda **_kw: real_client(transport=httpx.MockTransport(route)),
    )
    monkeypatch.setattr(
        MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens(cfg))
    )


def _orchestrator(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    users: list[dict[str, str]],
    src: _Directory | None,
    dst: _Directory,
) -> Orchestrator:
    """The tool started with this `users[]`. Without `src` the source is IMAP,
    which has no directory to ask."""
    _route(monkeypatch, src, dst)
    return Orchestrator(_config(tmp_path, users, m365_source=src is not None))


def _run(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    users: list[dict[str, str]],
    box: _Mailbox,
    src: _Directory | None,
    dst: _Directory,
    mode: str = "delta",
) -> int:
    """One pass with this `users[]`; returns the number of failed runs."""
    orch = _orchestrator(tmp_path, monkeypatch, users, src, dst)
    return orch.run_workload("mail", box.job, mode=mode, max_workers=2)


def _migrated_by_an_earlier_version(tmp_path: Path, user: str, *messages: str) -> None:
    """The state a finished full pass leaves, with no account ids recorded —
    what a state database looks like when the first sync predates the link."""
    init_db(tmp_path / "state.db")
    with session_scope() as s:
        for message in messages:
            upsert_item(s, user, "mail", message, dest_id=f"dest-{message}", status="done")
        upsert_folder(s, user, "mail", "Projects", "dest-folder", "Projects")
        save_cursor(s, user, "mail", f"after-{len(messages)}")
        s.add(JobRun(user_email=user, workload="mail", mode="full", status="done"))


def _filed_under() -> dict[str, int]:
    """source_id -> how many state rows (items, folders, cursors) it has."""
    counts: dict[str, int] = {}
    with session_scope() as s:
        for table in (ItemMap, FolderMap, SyncCursor):
            for name in s.execute(select(table.user_email)).scalars():
                counts[name] = counts.get(name, 0) + 1
    return counts


def _cutover(src: _Directory, dst: _Directory) -> None:
    src.rename(OLD_SRC, NEW_SRC)
    dst.rename(OLD_DST, NEW_DST)


def _tenants() -> tuple[_Directory, _Directory]:
    return _Directory({OLD_SRC: "src-alice"}), _Directory({OLD_DST: "dst-alice"})


# ── the link given in the config ─────────────────────────────────────────────


def test_a_delta_after_the_cutover_continues_the_migration_named_in_the_config(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1", "m2")
    src, dst = _tenants()
    _cutover(src, dst)
    box = _Mailbox("m1", "m2", "m3")  # m3 arrived after the full pass
    users = [{"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": OLD_SRC}]

    with caplog.at_level("INFO"):
        assert _run(tmp_path, monkeypatch, users, box, src, dst) == 0

    assert box.imported == [(NEW_SRC, "m3")]  # only what is new: nothing a second time
    assert _filed_under() == {NEW_SRC: 5}  # 3 items, 1 folder, 1 cursor: all of it moved
    with session_scope() as s:
        assert get_cursor(s, NEW_SRC, "mail") == "after-3"
        assert {r.user_email for r in s.query(JobRun)} == {NEW_SRC}  # the run log too
    assert any(
        f"{NEW_SRC} is the account migrated as {OLD_SRC}" in r.getMessage()
        for r in caplog.records
    )

    # The link stays in the config; later runs have nothing left to re-file.
    assert _run(tmp_path, monkeypatch, users, box, src, dst) == 0
    assert box.imported == [(NEW_SRC, "m3")] and _filed_under() == {NEW_SRC: 5}


def test_a_full_pass_under_the_new_name_does_not_import_the_mailbox_again(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1", "m2")
    src, dst = _tenants()
    _cutover(src, dst)
    box = _Mailbox("m1", "m2")
    users = [{"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": OLD_SRC}]
    assert _run(tmp_path, monkeypatch, users, box, src, dst, mode="full") == 0
    assert box.imported == []


def test_the_link_works_for_a_source_that_has_no_directory(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _migrated_by_an_earlier_version(tmp_path, "alice@old.example", "m1")
    dst = _Directory({NEW_DST: "dst-alice"})
    box = _Mailbox("m1", "m2")
    users = [{
        "source_id": "alice@new.example", "dest_id": NEW_DST,
        "previous_source_id": "Alice@Old.Example",  # typed again by hand: case differs
    }]
    assert _run(tmp_path, monkeypatch, users, box, None, dst) == 0  # IMAP source
    assert box.imported == [("alice@new.example", "m2")]


def test_renaming_only_the_destination_needs_no_link(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1")
    src, dst = _tenants()
    dst.rename(OLD_DST, NEW_DST)
    box = _Mailbox("m1", "m2")
    users = [{"source_id": OLD_SRC, "dest_id": NEW_DST}]
    assert _run(tmp_path, monkeypatch, users, box, src, dst) == 0
    assert box.imported == [(OLD_SRC, "m2")]


# ── recognised by directory id, with no link in the config ───────────────────


def test_an_account_seen_before_the_cutover_is_recognised_after_it(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    src, dst = _tenants()
    box = _Mailbox("m1", "m2")
    before = [{"source_id": OLD_SRC, "dest_id": OLD_DST}]
    assert _run(tmp_path, monkeypatch, before, box, src, dst, mode="full") == 0
    assert box.imported == [(OLD_SRC, "m1"), (OLD_SRC, "m2")]

    _cutover(src, dst)
    box.messages.append("m3")
    after = [{"source_id": NEW_SRC, "dest_id": NEW_DST}]  # names edited, nothing else
    assert _run(tmp_path, monkeypatch, after, box, src, dst) == 0

    assert box.imported[2:] == [(NEW_SRC, "m3")]
    assert _filed_under() == {NEW_SRC: 4}
    with session_scope() as s:
        links = {
            (a.user_email, a.source_account_id, a.dest_account_id)
            for a in s.query(AccountLink)
        }
    assert links == {(NEW_SRC, "src-alice", "dst-alice")}


def test_without_a_link_or_a_recorded_id_a_delta_refuses_and_says_how_to_link(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    # First sync by a version that recorded no ids, and no run before the cutover.
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1", "m2")
    src, dst = _tenants()
    _cutover(src, dst)
    box = _Mailbox("m1", "m2", "m3")
    users = [{"source_id": NEW_SRC, "dest_id": NEW_DST}]

    with caplog.at_level("ERROR"):
        assert _run(tmp_path, monkeypatch, users, box, src, dst) == 1

    assert box.imported == [] and _filed_under() == {OLD_SRC: 4}  # nothing imported or moved
    (message,) = [r.getMessage() for r in caplog.records]
    assert message.startswith(f"Skipped mail delta: no sync cursor for mail of {NEW_SRC}")
    assert "set users[].previous_source_id" in message


def test_the_same_source_account_mapped_to_another_destination_starts_from_nothing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    src = _Directory({OLD_SRC: "src-alice"})
    dst = _Directory({OLD_DST: "dst-alice", "archive@contoso.com": "dst-archive"})
    box = _Mailbox("m1")
    _run(tmp_path, monkeypatch, [{"source_id": OLD_SRC, "dest_id": OLD_DST}], box, src, dst, "full")

    src.rename(OLD_SRC, NEW_SRC)
    elsewhere = [{"source_id": NEW_SRC, "dest_id": "archive@contoso.com"}]
    with caplog.at_level("WARNING"):
        assert _run(tmp_path, monkeypatch, elsewhere, box, src, dst, mode="full") == 0

    # The recorded destination ids describe the other mailbox: not this migration's.
    assert box.imported == [(OLD_SRC, "m1"), (NEW_SRC, "m1")]
    assert _filed_under() == {OLD_SRC: 2, NEW_SRC: 2}
    assert any("different destination account" in r.getMessage() for r in caplog.records)


def test_state_is_not_taken_from_a_name_that_is_still_mapped(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # Two mappings that resolve to one source account (its sign-in name and its
    # object id): each keeps its own state.
    src = _Directory({OLD_SRC: "src-alice", "src-alice": "src-alice"})
    dst = _Directory({OLD_DST: "dst-alice", "archive@contoso.com": "dst-archive"})
    box = _Mailbox("m1")
    first = [{"source_id": OLD_SRC, "dest_id": OLD_DST}]
    _run(tmp_path, monkeypatch, first, box, src, dst, mode="full")

    both = [*first, {"source_id": "src-alice", "dest_id": OLD_DST}]
    assert _run(tmp_path, monkeypatch, both, box, src, dst, mode="full") == 0
    assert _filed_under() == {OLD_SRC: 2, "src-alice": 2}


# ── where the link cannot be honoured ────────────────────────────────────────


def test_a_link_to_state_that_cannot_be_joined_is_one_line_and_moves_nothing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1", "m2")
    with session_scope() as s:  # ...and a full pass was already run under the new name
        upsert_item(s, NEW_SRC, "mail", "m1", dest_id="dest-m1-again", status="done")
    src = _Directory({NEW_SRC: "src-alice", "bob@contoso-old.onmicrosoft.com": "src-bob"})
    dst = _Directory({NEW_DST: "dst-alice", "bob@contoso.com": "dst-bob"})
    box = _Mailbox("m1", "m2")
    users = [
        {"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": OLD_SRC},
        {"source_id": "bob@contoso-old.onmicrosoft.com", "dest_id": "bob@contoso.com"},
    ]

    with caplog.at_level("ERROR"):
        assert _run(tmp_path, monkeypatch, users, box, src, dst, mode="full") == 1

    assert {who for who, _ in box.imported} == {"bob@contoso-old.onmicrosoft.com"}
    assert _filed_under()[OLD_SRC] == 4 and _filed_under()[NEW_SRC] == 1
    (record,) = caplog.records
    assert record.exc_info is None  # for the operator to settle, not a crash
    assert record.getMessage().startswith(
        f"Skipped mail for {NEW_SRC}: state is recorded under both '{OLD_SRC}' and '{NEW_SRC}'"
    )


def test_a_previous_source_id_nothing_is_recorded_under_is_called_out(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1")
    src, dst = _tenants()
    _cutover(src, dst)
    users = [{"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": "alise@contoso.com"}]
    with caplog.at_level("WARNING"):
        assert _run(tmp_path, monkeypatch, users, _Mailbox("m1"), src, dst) == 1  # no cursor
    assert any(
        "nothing is recorded under previous_source_id 'alise@contoso.com'" in r.getMessage()
        for r in caplog.records
    )
    assert _filed_under() == {OLD_SRC: 3}


def test_whatif_leaves_the_state_where_it_is(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1")
    src, dst = _tenants()
    _cutover(src, dst)
    users = [{"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": OLD_SRC}]
    seen: list[str] = []

    def inventory(ctx: JobContext) -> None:
        seen.append(ctx.user.source_id)

    monkeypatch.setattr(_Mailbox, "job", lambda self, ctx: inventory(ctx))
    assert _run(tmp_path, monkeypatch, users, _Mailbox(), src, dst, mode="whatif") == 0
    assert seen == [NEW_SRC] and _filed_under() == {OLD_SRC: 3}


# ── recording the ids without running a pass (`migrator record-accounts`) ────


def _links() -> set[tuple[str, str | None, str | None]]:
    with session_scope() as s:
        return {
            (a.user_email, a.source_account_id, a.dest_account_id)
            for a in s.query(AccountLink)
        }


def test_recording_the_ids_before_the_cutover_is_enough_to_be_recognised_after_it(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # The first sync predates the id record, and there is no time for a delta.
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1", "m2")
    src, dst = _tenants()
    before = [{"source_id": OLD_SRC, "dest_id": OLD_DST}]

    result = _orchestrator(tmp_path, monkeypatch, before, src, dst).record_accounts()

    assert result == AccountsRecorded(total=1, failed=0, with_source_id=1, without_state=[])
    assert _links() == {(OLD_SRC, "src-alice", "dst-alice")}
    # One directory lookup per side: no mailbox is probed, nothing is written.
    assert src.asked == [f"/v1.0/users/{OLD_SRC}"]
    assert dst.asked == [f"/v1.0/users/{OLD_DST}"]
    assert _filed_under() == {OLD_SRC: 4}  # no pass ran: the migration state is untouched
    with session_scope() as s:
        assert s.query(JobRun).count() == 1  # ...and no run was logged

    _cutover(src, dst)
    box = _Mailbox("m1", "m2", "m3")
    after = [{"source_id": NEW_SRC, "dest_id": NEW_DST}]  # no previous_source_id
    assert _run(tmp_path, monkeypatch, after, box, src, dst) == 0
    assert box.imported == [(NEW_SRC, "m3")]


def test_recording_after_the_config_edit_ties_accounts_and_names_the_ones_left_untied(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    old_bob, new_bob = "bob@contoso.com", "bob@contoso-old.onmicrosoft.com"
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1")
    _migrated_by_an_earlier_version(tmp_path, old_bob, "m1")
    src = _Directory({NEW_SRC: "src-alice", new_bob: "src-bob"})
    dst = _Directory({NEW_DST: "dst-alice", old_bob: "dst-bob"})
    users = [
        {"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": OLD_SRC},
        {"source_id": new_bob, "dest_id": old_bob},  # renamed, and the link was forgotten
    ]

    result = _orchestrator(tmp_path, monkeypatch, users, src, dst).record_accounts()

    assert (result.total, result.failed) == (2, 0)
    assert result.without_state == [new_bob]  # what a delta would refuse, found beforehand
    assert _filed_under() == {NEW_SRC: 3, old_bob: 3}  # alice is tied; bob's state waits


def test_an_account_that_does_not_resolve_is_reported_and_the_others_recorded(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    src = _Directory({OLD_SRC: "src-alice", "carol@contoso.com": "src-carol"})
    dst = _Directory({OLD_DST: "dst-alice"})  # carol has no destination account yet
    users = [
        {"source_id": OLD_SRC, "dest_id": OLD_DST},
        {"source_id": "carol@contoso.com", "dest_id": "carol@contoso-new.onmicrosoft.us"},
    ]
    with caplog.at_level("ERROR"):
        result = _orchestrator(tmp_path, monkeypatch, users, src, dst).record_accounts()

    assert (result.total, result.failed, result.with_source_id) == (2, 1, 1)
    assert _links() == {(OLD_SRC, "src-alice", "dst-alice")}
    first, explained = (r.getMessage() for r in caplog.records)
    assert first == (
        "Not recorded: carol@contoso.com — destination: "
        "no user 'carol@contoso-new.onmicrosoft.us'."
    )
    assert explained.startswith("1 of 2 account(s) not recorded. Destination tenant dst-tenant")
    assert all(r.exc_info is None for r in caplog.records)


def test_only_the_named_users_are_recorded(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    src = _Directory({OLD_SRC: "src-alice", "bob@contoso.com": "src-bob"})
    dst = _Directory({OLD_DST: "dst-alice", "bob@new.us": "dst-bob"})
    users = [
        {"source_id": OLD_SRC, "dest_id": OLD_DST},
        {"source_id": "bob@contoso.com", "dest_id": "bob@new.us"},
    ]
    orch = _orchestrator(tmp_path, monkeypatch, users, src, dst)
    assert orch.record_accounts([orch.config.users[1]]).total == 1
    assert _links() == {("bob@contoso.com", "src-bob", "dst-bob")}


def _record_accounts_cli(
    tmp_path: Path, users: list[dict[str, str]], source: dict[str, str]
) -> tuple[int, str]:
    config = tmp_path / "config.yaml"
    config.write_text(yaml.safe_dump({
        "state_db": str(tmp_path / "state.db"),
        "log_file": None,
        "source": source,
        "destination": {
            "tenant_id": "dst-tenant", "client_id": "c", "client_secret": "s",
            "cloud": "gcc_high",
        },
        "users": users,
    }), encoding="utf-8")
    result = CliRunner().invoke(
        app, ["record-accounts", "--config", str(config)], env={"COLUMNS": "250"}
    )
    return result.exit_code, " ".join(result.output.split())


_M365 = {"type": "microsoft365", "tenant_id": "src-tenant", "client_id": "c", "client_secret": "s"}


def test_the_command_records_every_account_and_exits_0(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _migrated_by_an_earlier_version(tmp_path, OLD_SRC, "m1")
    _route(monkeypatch, *_tenants())
    code, out = _record_accounts_cli(tmp_path, [{"source_id": OLD_SRC, "dest_id": OLD_DST}], _M365)
    assert code == 0
    assert "Recorded the account ids of 1 of 1 user(s)." in out
    assert "previous_source_id" not in out  # nothing to tie, nothing to warn about
    assert _links() == {(OLD_SRC, "src-alice", "dst-alice")}


def test_the_command_exits_1_when_an_account_could_not_be_recorded(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _route(monkeypatch, _Directory({}), _Directory({OLD_DST: "dst-alice"}))
    code, out = _record_accounts_cli(tmp_path, [{"source_id": OLD_SRC, "dest_id": OLD_DST}], _M365)
    assert code == 1
    assert "Recorded the account ids of 0 of 1 user(s)." in out
    assert "1 account(s) could not be recorded" in out


def test_the_command_says_when_the_source_has_no_ids_and_who_has_no_state(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _route(monkeypatch, None, _Directory({NEW_DST: "dst-alice"}))
    code, out = _record_accounts_cli(
        tmp_path,
        [{"source_id": "alice@new.example", "dest_id": NEW_DST}],
        {"type": "imap", "host": "imap.example"},
    )
    assert code == 0
    assert "A 'imap' source has no directory id to record" in out
    assert (
        "1 of them have nothing migrated under their source_id and name no "
        "previous_source_id: alice@new.example That is expected before an account's first pass."
    ) in out
    assert "set users[].previous_source_id before running a delta" in out
    assert _links() == {("alice@new.example", None, "dst-alice")}  # the destination's is kept


def test_the_command_tells_a_missing_link_from_a_link_to_state_that_is_not_there(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # Eight renamed accounts, all linked in the config; this state database only
    # ever saw the first of them.
    old = [f"user{i}@contoso.com" for i in range(8)]
    new = [f"user{i}@contoso-old.onmicrosoft.com" for i in range(8)]
    _migrated_by_an_earlier_version(tmp_path, old[0], "m1")
    src = _Directory({name: f"src-{i}" for i, name in enumerate(new)})
    dst = _Directory({name: f"dst-{i}" for i, name in enumerate(old)})
    _route(monkeypatch, src, dst)
    users = [
        {"source_id": n, "dest_id": o, "previous_source_id": o}
        for n, o in zip(new, old, strict=True)
    ]

    code, out = _record_accounts_cli(tmp_path, users, _M365)

    assert code == 0 and "Recorded the account ids of 8 of 8 user(s)." in out
    assert (
        "7 of them have nothing migrated under their source_id or under their "
        "previous_source_id in"
    ) in out
    assert str(tmp_path / "state.db") in out  # which database was looked in
    for n, o in list(zip(new, old, strict=True))[1:]:  # every one of them, with its link
        assert f"{n} (previous_source_id: {o})" in out
    assert new[0] + " (previous" not in out  # the one that was tied is not listed
    # The link is there, so the advice is not to set it.
    assert "it is the state that is missing" in out
    assert "set users[].previous_source_id" not in out
    assert _filed_under() == {new[0]: 3}


# ── the config ───────────────────────────────────────────────────────────────


def _users(*users: dict[str, str]) -> list[UserMapping]:
    return Config.model_validate({
        "source": {"type": "imap", "host": "h"},
        "destination": {"tenant_id": "t", "client_id": "c", "client_secret": "s"},
        "users": list(users),
    }).users


def test_a_previous_source_id_must_say_whose_state_it_is() -> None:
    with pytest.raises(ValidationError, match="is the source_id of another mapping"):
        _users(
            {"source_id": "a@new", "dest_id": "a@d", "previous_source_id": "B@old"},
            {"source_id": "b@old", "dest_id": "b@d"},
        )
    with pytest.raises(ValidationError, match="is given for both a@new and b@new"):
        _users(
            {"source_id": "a@new", "dest_id": "a@d", "previous_source_id": "x@old"},
            {"source_id": "b@new", "dest_id": "b@d", "previous_source_id": "X@old"},
        )


def test_a_previous_source_id_that_says_nothing_is_dropped() -> None:
    same, blank, renamed = _users(
        {"source_id": "a@x", "dest_id": "a@d", "previous_source_id": "a@x"},
        {"source_id": "b@x", "dest_id": "b@d", "previous_source_id": "  "},
        {"source_id": "c@new", "dest_id": "c@d", "previous_source_id": " c@old "},
    )
    assert (same.previous_source_id, blank.previous_source_id) == (None, None)
    assert renamed.previous_source_id == "c@old"


def test_the_mapping_csv_takes_the_previous_source_id(tmp_path: Path) -> None:
    csv = tmp_path / "users.csv"
    csv.write_text(
        "source_id,dest_id,previous_source_id\n"
        f"{NEW_SRC},{NEW_DST},{OLD_SRC}\n"
        "bob@contoso-old.onmicrosoft.com,bob@contoso.com,\n",
        encoding="utf-8",
    )
    assert parse_mapping_csv(csv) == [
        {"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": OLD_SRC},
        {"source_id": "bob@contoso-old.onmicrosoft.com", "dest_id": "bob@contoso.com"},
    ]


def test_events_that_still_carry_the_earlier_name_are_remapped() -> None:
    identities = IdentityMap(_users(
        {"source_id": NEW_SRC, "dest_id": NEW_DST, "previous_source_id": "alice@legacy.example"},
    ))
    assert identities.map_address("Alice@Legacy.Example") == NEW_DST
    assert identities.map_address(NEW_SRC) == NEW_DST
    assert identities.map_address("someone@elsewhere.example") == "someone@elsewhere.example"


# ── the state store ──────────────────────────────────────────────────────────


def test_rename_user_moves_one_accounts_rows_and_no_one_elses(tmp_path: Path) -> None:
    _migrated_by_an_earlier_version(tmp_path, "old@x", "m1", "m2")
    _migrated_by_an_earlier_version(tmp_path, "other@x", "m1")
    with session_scope() as s:
        s.add(AccountLink(user_email="old@x", source_account_id="oid", dest_account_id="did"))
        s.add(JobRun(user_email="new@x", workload="mail", mode="delta", status="failed"))
    with session_scope() as s:
        # A run log under the new name (a delta that was refused) is not state.
        assert rename_user(s, "old@x", "new@x") == 4
    assert _filed_under() == {"new@x": 4, "other@x": 3}
    with session_scope() as s:
        assert is_done(s, "new@x", "mail", "m2") and not is_done(s, "old@x", "mail", "m2")
        assert sorted(r.user_email for r in s.query(JobRun)) == ["new@x", "new@x", "other@x"]
        assert s.query(AccountLink).count() == 0  # re-recorded by the run under the new name


def test_rename_user_refuses_to_merge_two_migrations(tmp_path: Path) -> None:
    _migrated_by_an_earlier_version(tmp_path, "old@x", "m1")
    _migrated_by_an_earlier_version(tmp_path, "new@x", "m1")
    with pytest.raises(StateConflict, match="recorded under both 'old@x' and 'new@x'"):
        with session_scope() as s:
            rename_user(s, "old@x", "new@x")
    assert _filed_under() == {"old@x": 3, "new@x": 3}


def test_rename_user_does_not_make_old_failures_look_like_this_runs(tmp_path: Path) -> None:
    init_db(tmp_path / "state.db")
    long_ago = datetime(2026, 1, 1)
    with session_scope() as s:
        upsert_item(s, "old@x", "mail", "m1", status="failed", last_error="then")
        save_cursor(s, "old@x", "mail", "c")
        s.execute(update(ItemMap).values(updated_at=long_ago))
        s.execute(update(SyncCursor).values(updated_at=long_ago))
    with session_scope() as s:
        rename_user(s, "old@x", "new@x")
    with session_scope() as s:
        assert s.execute(select(ItemMap.updated_at)).scalar_one() == long_ago
        assert s.execute(select(SyncCursor.updated_at)).scalar_one() == long_ago
        # The CLI exit code counts failures stamped during the run.
        assert count_failed_items_since(s, datetime(2026, 6, 1)) == 0


def test_state_key_finds_the_spelling_state_was_filed_under(tmp_path: Path) -> None:
    _migrated_by_an_earlier_version(tmp_path, "Alice@Contoso.com", "m1")
    with session_scope() as s:
        assert state_key(s, "alice@contoso.com") == "Alice@Contoso.com"
        assert state_key(s, "Alice@Contoso.com") == "Alice@Contoso.com"
        assert state_key(s, "bob@contoso.com") is None
