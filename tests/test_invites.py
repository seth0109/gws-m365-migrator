"""`migrator whatif-invites`: the mail a calendar pass would cause.

Graph mails an invitation to every attendee of an event created with
attendees, and that cannot be turned off. What these tests pin: the count is
one email per attendee per event the job would create, at the address the job
would send to; the mailbox owner is not invited; "external" means outside the
domains the mappings name (plus the ones given by hand); occurrences the job
would change or delete on a series are counted apart from the invitations; and
finding all this out reads the source only.
"""
from __future__ import annotations

import csv
from collections.abc import Iterator
from pathlib import Path
from typing import Any

import httpx
import pytest
import yaml
from typer.testing import CliRunner

from migrator.auth.ms_auth import MSTokenProvider
from migrator.cli import app
from migrator.config import Config, UserMapping
from migrator.connectors.base import BaseSource, CalendarRef, SourceEvent
from migrator.context import JobContext
from migrator.invites import (
    CANCELLATION,
    INVITATION,
    UPDATE,
    InviteReport,
    internal_domains,
)
from migrator.microsoft import graph_client
from migrator.orchestrator import Orchestrator
from migrator.state.db import session_scope
from migrator.state.models import ItemMap, SyncCursor

ALICE = UserMapping(source_id="alice@old.example", dest_id="alice@new.example")
BOB = UserMapping(source_id="bob@old.example", dest_id="bob@new.example")


def _config(tmp_path: Path | None = None, **extra: Any) -> Config:
    raw: dict[str, Any] = {
        "source": {"type": "imap", "host": "h"},
        "destination": {"tenant_id": "t", "client_id": "c", "client_secret": "s"},
        "users": [ALICE.model_dump(), BOB.model_dump()],
        **extra,
    }
    if tmp_path is not None:
        raw |= {"state_db": str(tmp_path / "state.db"), "log_file": None}
    return Config.model_validate(raw)


def _attendees(*addresses: str) -> list[dict[str, Any]]:
    return [{"emailAddress": {"address": a, "name": a}, "type": "required"} for a in addresses]


def _event(eid: str, *addresses: str, **kw: Any) -> SourceEvent:
    body: dict[str, Any] = {"subject": eid}
    if addresses:
        body["attendees"] = _attendees(*addresses)
    return SourceEvent(source_id=eid, graph_body=body, subject=f"Subject of {eid}", **kw)


def _cancelled(eid: str, **kw: Any) -> SourceEvent:
    return SourceEvent(source_id=eid, graph_body={}, is_cancelled=True, **kw)


class _Src(BaseSource):
    """Calendars per source user: {source_id: {calendar name: [events]}}."""

    capabilities = {"calendar"}

    def __init__(self, calendars: dict[str, dict[str, list[SourceEvent]]]) -> None:
        super().__init__()
        self.calendars = calendars
        self.asked_since: list[str | None] = []

    def list_calendars(self, user: UserMapping) -> list[CalendarRef]:
        return [CalendarRef(cal_id=name, name=name) for name in self.calendars[user.source_id]]

    def iter_events(
        self, user: UserMapping, cal: CalendarRef, since: str | None
    ) -> Iterator[SourceEvent]:
        self.asked_since.append(since)
        yield from self.calendars[user.source_id][cal.name]


def _collect(
    events: list[SourceEvent],
    user: UserMapping = ALICE,
    report: InviteReport | None = None,
    config: Config | None = None,
) -> InviteReport:
    config = config or _config()
    report = report or InviteReport(config)
    src = _Src({user.source_id: {"Calendar": events}})
    report.collect(JobContext(user, src, None, "whatif", config))
    return report


def _numbers(report: InviteReport, kind: str = INVITATION) -> tuple[int, int, int, int]:
    c = report.by_kind[kind]
    return c.events, c.emails, c.internal, c.external


# ── which domains are the organisation's own ──────────────────────────────────


def test_internal_domains_are_the_ones_the_mappings_name() -> None:
    cfg = _config(users=[
        {"source_id": "a@Old.example", "dest_id": "a@new.example"},
        {"source_id": "b@corp.example", "dest_id": "b@new.example",
         "previous_source_id": "b@before.example"},
        # An object id is a valid dest_id and names no domain.
        {"source_id": "c@old.example", "dest_id": "7d1b2c7e-0000-4000-8000-000000000001"},
    ])
    assert internal_domains(cfg) == {
        "old.example", "new.example", "corp.example", "before.example",
    }


def test_internal_domains_take_the_google_admin_and_the_ones_given_by_hand() -> None:
    cfg = _config(source={
        "type": "google_workspace", "service_account_key_file": "k.json",
        "admin_email": "admin@workspace.example",
    })
    assert internal_domains(cfg, ["Alias.Example", " @brand.example ", ""]) == {
        "old.example", "new.example", "workspace.example", "alias.example", "brand.example",
    }


# ── who one event would mail ──────────────────────────────────────────────────


def test_an_event_is_one_email_per_attendee_and_the_owner_is_not_invited() -> None:
    report = _collect([
        _event("e1", "alice@old.example", "bob@old.example", "pat@partner.example"),
    ])
    # Alice's copy is created in her mailbox: she is its organizer, not a recipient.
    assert _numbers(report) == (1, 2, 1, 1)
    assert report.external_domains == {"partner.example": 1}


def test_recipients_are_the_addresses_the_job_would_send_to() -> None:
    report = InviteReport(_config())
    body = {"attendees": _attendees(
        "Bob@Old.example",  # a mapped account: rewritten to its destination
        "carol@old.example",  # not mapped, but in a domain of ours: sent as it is
        "pat@partner.example",
    )}
    assert report.recipients(body, ALICE) == (
        ["bob@new.example", "carol@old.example"], ["pat@partner.example"],
    )


def test_an_attendee_listed_twice_is_mailed_once() -> None:
    report = _collect([
        # Before and after the remap these are one mailbox; so are the two spellings.
        _event("e1", "bob@old.example", "bob@new.example", "Pat@Partner.example",
               "pat@partner.example"),
    ])
    assert _numbers(report) == (1, 2, 1, 1)


def test_the_owner_is_recognised_under_every_name_the_mapping_has() -> None:
    renamed = UserMapping(
        source_id="alice@old.example", dest_id="alice@new.example",
        previous_source_id="alice@before.example",
    )
    cfg = _config(users=[renamed.model_dump(), BOB.model_dump()])
    report = _collect(
        [_event("e1", "ALICE@old.example", "alice@new.example", "alice@before.example",
                "bob@old.example")],
        user=renamed, config=cfg,
    )
    assert _numbers(report) == (1, 1, 1, 0)


def test_a_mapped_account_is_internal_even_when_its_destination_names_no_domain() -> None:
    cfg = _config(users=[
        ALICE.model_dump(),
        {"source_id": "bob@elsewhere.example", "dest_id": "7d1b2c7e-0000-4000-8000-000000000001"},
    ])
    report = _collect([_event("e1", "bob@elsewhere.example")], config=cfg)
    assert _numbers(report) == (1, 1, 1, 0)


def test_a_domain_given_by_hand_is_internal_and_a_subdomain_is_not() -> None:
    cfg = _config()
    events = [_event("e1", "x@alias.example", "y@eu.new.example")]
    assert _numbers(_collect(events, config=cfg)) == (1, 2, 0, 2)
    by_hand = InviteReport(cfg, ["alias.example"])
    assert _numbers(_collect(events, report=by_hand, config=cfg)) == (1, 2, 1, 1)
    assert by_hand.external_domains == {"eu.new.example": 1}


def test_malformed_attendees_are_passed_over() -> None:
    event = SourceEvent(source_id="e1", graph_body={"attendees": [
        {"type": "required"},
        {"emailAddress": {}},
        {"emailAddress": {"address": "  "}},
        {"emailAddress": {"address": None}},
        "not-a-dict",
        {"emailAddress": {"address": "/o=ExchangeLabs/cn=Recipients/cn=old"}},
    ]})
    report = _collect([event])
    # The X.500 address is one Exchange would still try: counted, under no domain.
    assert _numbers(report) == (1, 1, 0, 1)
    assert report.external_domains == {"(no domain)": 1}
    assert _numbers(_collect([SourceEvent(source_id="e2", graph_body={"attendees": None})])) == (
        0, 0, 0, 0,
    )


# ── which events send anything ────────────────────────────────────────────────


def test_only_events_the_job_would_create_with_attendees_send_invitations() -> None:
    report = _collect([
        _event("meeting", "bob@old.example", "pat@partner.example"),
        _event("appointment"),  # no attendees: nobody to invite
        _event("alone", "alice@old.example"),  # only the owner
        _cancelled("gone"),  # never created
    ])
    assert _numbers(report) == (1, 2, 1, 1)
    assert report.events_read == 4
    assert report.total.emails == 2


def test_a_meeting_in_two_migrated_calendars_is_sent_from_both() -> None:
    cfg = _config()
    report = InviteReport(cfg)
    people = ("alice@old.example", "bob@old.example", "pat@partner.example")
    for user in (ALICE, BOB):
        _collect([_event("m1", *people)], user=user, report=report, config=cfg)
    assert _numbers(report) == (2, 4, 2, 2)
    assert {name: (c.events, c.emails, c.external) for name, c in report.by_user.items()} == {
        "alice@old.example": (1, 2, 1), "bob@old.example": (1, 2, 1),
    }
    assert report.external_domains == {"partner.example": 2}


def test_every_calendar_of_the_user_is_read_from_the_start() -> None:
    cfg = _config()
    report = InviteReport(cfg)
    src = _Src({"alice@old.example": {
        "Calendar": [_event("e1", "pat@partner.example")],
        "Team": [_event("e2", "bob@old.example"), _event("e3", "sam@vendor.example")],
    }})
    ctx = JobContext(ALICE, src, None, "whatif", cfg)
    report.collect(ctx)
    assert _numbers(report) == (3, 3, 1, 2)
    assert src.asked_since == [None, None]  # the whole calendar, never a delta
    assert ctx.progress.completed == 3  # and the user's progress row moves


def test_a_user_with_nothing_to_send_is_still_in_the_report() -> None:
    report = _collect([_event("appointment")])
    assert {n: c.emails for n, c in report.by_user.items()} == {"alice@old.example": 0}


def test_changed_and_deleted_occurrences_are_counted_apart_from_invitations() -> None:
    report = _collect([
        # Listed before its series: the listing promises no order.
        _event("moved", "bob@old.example", "pat@partner.example", "new@vendor.example",
               master_source_id="series", original_start="2026-03-10T09:00:00+00:00"),
        _event("series", "bob@old.example", "pat@partner.example"),
        _cancelled("dropped", master_source_id="series", original_start="2026-03-17"),
    ])
    assert _numbers(report, INVITATION) == (1, 2, 1, 1)
    # The update goes to the occurrence's own attendees...
    assert _numbers(report, UPDATE) == (1, 3, 1, 2)
    # ...and a deleted occurrence carries none, so its notice goes to the series'.
    assert _numbers(report, CANCELLATION) == (1, 2, 1, 1)
    total = report.total
    assert (total.events, total.emails, total.internal, total.external) == (3, 7, 3, 4)
    assert report.by_user["alice@old.example"].emails == 7


def test_an_occurrence_the_job_cannot_place_sends_nothing() -> None:
    report = _collect([
        _event("series", "pat@partner.example"),
        _cancelled("cancelled-series"),
        # Its series is not in the listing, or was itself cancelled: the job
        # fails the item before it calls Graph.
        _event("orphan", "pat@partner.example", master_source_id="missing",
               original_start="2026-03-10"),
        _cancelled("orphan-2", master_source_id="cancelled-series", original_start="2026-03-10"),
        # No original start to find the occurrence by.
        _event("unplaced", "pat@partner.example", master_source_id="series"),
    ])
    assert _numbers(report, INVITATION) == (1, 1, 0, 1)
    assert report.total.emails == 1 and report.events_read == 5


def test_a_source_without_calendars_is_refused() -> None:
    class _MailOnly(BaseSource):
        capabilities = {"mail"}

    cfg = _config()
    with pytest.raises(RuntimeError, match="does not support the 'calendar' workload"):
        InviteReport(cfg).collect(JobContext(ALICE, _MailOnly(), None, "whatif", cfg))


# ── the detail file ───────────────────────────────────────────────────────────


def test_detail_csv_has_a_row_for_each_event_that_would_mail_someone(tmp_path: Path) -> None:
    cfg = _config()
    out = tmp_path / "invites_manifest.csv"
    with InviteReport(cfg, detail=out) as report:
        _collect(
            [
                _event("m1", "bob@old.example", "pat@partner.example", "sam@vendor.example"),
                _event("appointment"),
                _cancelled("x1", master_source_id="m1", original_start="2026-03-17"),
            ],
            report=report, config=cfg,
        )
    with out.open(encoding="utf-8", newline="") as fh:
        rows = list(csv.DictReader(fh))
    assert rows == [
        {
            "source_user": "alice@old.example", "dest_user": "alice@new.example",
            "calendar": "Calendar", "source_id": "m1", "subject": "Subject of m1",
            "kind": "invitation", "emails": "3", "external": "2",
            "internal_recipients": "bob@new.example",
            "external_recipients": "pat@partner.example; sam@vendor.example",
        },
        {
            "source_user": "alice@old.example", "dest_user": "alice@new.example",
            "calendar": "Calendar", "source_id": "x1", "subject": "",
            "kind": "cancellation", "emails": "3", "external": "2",
            "internal_recipients": "bob@new.example",
            "external_recipients": "pat@partner.example; sam@vendor.example",
        },
    ]
    # The rows add up to the totals that are printed.
    assert sum(int(r["emails"]) for r in rows) == report.total.emails == 6
    assert sum(int(r["external"]) for r in rows) == report.total.external == 4


# ── through the orchestrator ──────────────────────────────────────────────────


def test_whatif_invites_reads_the_source_only(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def no_tokens(cls: type, cfg: Any) -> Any:
        raise AssertionError("a whatif must not sign in to a tenant")

    monkeypatch.setattr(MSTokenProvider, "from_config", classmethod(no_tokens))
    # Switched off is how a tenant waits for this number: it must still be counted.
    orch = Orchestrator(_config(tmp_path, workloads={"calendar": {"enabled": False}}))
    src = _Src({
        "alice@old.example": {"Calendar": [_event("e1", "bob@old.example", "p@partner.example")]},
        "bob@old.example": {"Calendar": [_event("e2", "q@partner.example")]},
    })
    monkeypatch.setattr(orch, "_build_source", lambda: src)

    report = orch.whatif_invites()

    assert report.failed_users == 0
    assert _numbers(report) == (2, 3, 1, 2)
    assert report.detail is None
    with session_scope() as s:  # nothing is recorded as migrated, no cursor is seeded
        assert s.query(ItemMap).count() == 0 and s.query(SyncCursor).count() == 0


def test_a_user_whose_calendar_cannot_be_read_is_counted_as_failed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    class _Broken(_Src):
        def iter_events(
            self, user: UserMapping, cal: CalendarRef, since: str | None
        ) -> Iterator[SourceEvent]:
            if user.source_id == "bob@old.example":
                raise RuntimeError("calendar unavailable")
            yield from super().iter_events(user, cal, since)

    orch = Orchestrator(_config(tmp_path))
    src = _Broken({
        "alice@old.example": {"Calendar": [_event("e1", "p@partner.example")]},
        "bob@old.example": {"Calendar": [_event("e2", "q@partner.example")]},
    })
    monkeypatch.setattr(orch, "_build_source", lambda: src)

    with caplog.at_level("CRITICAL"):  # the traceback is the orchestrator's, not under test
        report = orch.whatif_invites(detail=tmp_path / "invites_manifest.csv")

    assert report.failed_users == 1
    assert _numbers(report) == (1, 1, 0, 1)  # what could be read is still counted
    only_alice = orch.whatif_invites([ALICE])
    assert only_alice.failed_users == 0 and list(only_alice.by_user) == ["alice@old.example"]


# ── the command, against a Microsoft 365 source tenant ────────────────────────


def _graph_attendee(address: str) -> dict[str, Any]:
    return {
        "type": "required", "status": {"response": "none"},
        "emailAddress": {"name": address.split("@")[0], "address": address},
    }


_SOURCE_EVENTS: dict[str, list[dict[str, Any]]] = {
    "alice@old.example": [
        {
            "id": "A1", "subject": "Quarterly review", "changeKey": "k1",
            "isOrganizer": True, "isCancelled": False,
            "attendees": [
                _graph_attendee("bob@old.example"),
                _graph_attendee("pat@partner.example"),
                _graph_attendee("sam@vendor.example"),
            ],
        },
        {"id": "A2", "subject": "Dentist", "changeKey": "k2", "attendees": []},
        {
            "id": "A3", "subject": "Called off", "changeKey": "k3", "isCancelled": True,
            "attendees": [_graph_attendee("pat@partner.example")],
        },
    ],
    "bob@old.example": [
        {
            # Bob's own copy of Alice's meeting: he is listed on it himself.
            "id": "B1", "subject": "Quarterly review", "changeKey": "k4", "isOrganizer": False,
            "attendees": [
                _graph_attendee("alice@old.example"),
                _graph_attendee("bob@old.example"),
                _graph_attendee("pat@partner.example"),
                _graph_attendee("sam@vendor.example"),
            ],
        },
    ],
}


def _source_tenant(req: httpx.Request) -> httpx.Response:
    assert req.method == "GET", "the source is only ever read"
    assert req.url.host == "graph.microsoft.com", "the destination is never contacted"
    parts = req.url.path.removeprefix("/v1.0/users/").split("/")
    name = parts[0].removeprefix("id-")
    if len(parts) == 1:
        if name not in _SOURCE_EVENTS:
            return httpx.Response(404, json={"error": {
                "code": "Request_ResourceNotFound", "message": f"Resource '{name}' does not exist.",
            }})
        return httpx.Response(200, json={"id": f"id-{name}", "userPrincipalName": name})
    if parts[1:] == ["calendars"]:
        return httpx.Response(200, json={"value": [{"id": "cal", "name": "Calendar"}]})
    if parts[1:] == ["calendars", "cal", "events"]:
        events = _SOURCE_EVENTS[name]
        if req.url.params.get("$count") == "true":
            return httpx.Response(200, json={"@odata.count": len(events), "value": []})
        return httpx.Response(200, json={"value": events})
    if req.url.path == "/v1.0/users":  # sign-in names like the one that was not found
        return httpx.Response(200, json={"value": []})
    raise AssertionError(f"unexpected request {req.method} {req.url}")


def _run_command(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *args: str,
    users: tuple[str, ...] = ("alice", "bob"),
    source: dict[str, Any] | None = None,
) -> tuple[int, str]:
    class _Tokens:
        graph_base = "https://graph.microsoft.com/v1.0"

        def get_token(self) -> str:
            return "tok"

    real_client = httpx.Client
    monkeypatch.setattr(
        graph_client.httpx, "Client",
        lambda **_kw: real_client(transport=httpx.MockTransport(_source_tenant)),
    )
    monkeypatch.setattr(MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens()))
    monkeypatch.chdir(tmp_path)  # the default --output lands in the working directory
    config = tmp_path / "config.yaml"
    config.write_text(yaml.safe_dump({
        "state_db": str(tmp_path / "state.db"),
        "log_file": None,
        "source": source or {
            "type": "microsoft365", "tenant_id": "src", "client_id": "c", "client_secret": "s",
        },
        "destination": {
            "tenant_id": "dst", "client_id": "c", "client_secret": "s", "cloud": "gcc_high",
        },
        "users": [{"source_id": f"{u}@old.example", "dest_id": f"{u}@new.example"} for u in users],
        "rate_limits": {
            "graph_requests_per_second": 1000, "graph_requests_per_mailbox_per_minute": 60000,
        },
    }), encoding="utf-8")
    result = CliRunner().invoke(
        app, ["whatif-invites", "--config", str(config), *args], env={"COLUMNS": "400"}
    )
    return result.exit_code, " ".join(result.output.split())


def test_the_command_prints_the_emails_and_how_many_are_external(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(tmp_path, monkeypatch)

    assert code == 0
    # Alice's copy mails bob, pat and sam; Bob's copy mails alice, pat and sam.
    assert "A calendar pass would send 6 invitation email(s), 4 of them to external" in out
    assert "4 event(s) read in the calendars of 2 user(s)" in out
    assert "Creates an event with attendees: invitation 2 6 2 4" in out
    assert "alice@old.example 1 3 1 2" in out and "bob@old.example 1 3 1 2" in out
    assert "External emails by domain: partner.example 2, vendor.example 2" in out
    assert "every address in new.example, old.example." in out
    assert "update (at most)" not in out  # nothing of the kind here: no empty rows
    assert "are listed in invites_manifest.csv (2 row(s))" in out
    with (tmp_path / "invites_manifest.csv").open(encoding="utf-8", newline="") as fh:
        rows = list(csv.DictReader(fh))
    assert [(r["source_user"], r["subject"], r["emails"], r["external"]) for r in rows] in (
        [("alice@old.example", "Quarterly review", "3", "2"),
         ("bob@old.example", "Quarterly review", "3", "2")],
        [("bob@old.example", "Quarterly review", "3", "2"),
         ("alice@old.example", "Quarterly review", "3", "2")],
    )
    assert rows[0]["internal_recipients"] in ("bob@new.example", "alice@new.example")


def test_the_command_takes_one_user_an_output_path_and_domains_of_your_own(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    out_file = tmp_path / "pilot_manifest.csv"
    code, out = _run_command(
        tmp_path, monkeypatch,
        "--user", "alice@old.example", "-o", str(out_file), "-d", "vendor.example",
    )
    assert code == 0
    assert "would send 3 invitation email(s), 1 of them to external" in out
    assert "every address in new.example, old.example, vendor.example." in out
    assert out_file.exists() and not (tmp_path / "invites_manifest.csv").exists()


def test_an_account_that_cannot_be_read_makes_the_numbers_a_lower_bound(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(tmp_path, monkeypatch, users=("alice", "carol"))
    assert code == 1
    assert "would send 3 invitation email(s), 2 of them to external" in out
    assert "The calendars of 1 user(s) could not be read to the end" in out
    assert "the real numbers are higher than these" in out


def test_a_source_without_calendars_is_one_line(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(
        tmp_path, monkeypatch, source={"type": "imap", "host": "imap.example"}
    )
    assert code == 1
    assert "Source 'imap' does not support the 'calendar' workload" in out
    assert not (tmp_path / "invites_manifest.csv").exists()
