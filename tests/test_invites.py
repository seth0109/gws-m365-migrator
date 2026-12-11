"""`migrator whatif-invites`: the invitation mail migrated calendars would cause.

Graph mails an invitation to every attendee of an event created with
attendees, and that cannot be turned off. What these tests pin: by default the
count is the upcoming meetings the migrated user organises, one email per
attendee, at the address the job would send to; the mailbox owner is not
invited; "external" means outside the domains the mappings name (plus the ones
given by hand); what is left out is said, with the reason, next to what the
calendar job would send as it is today; the CSV has one row per email with the
sender and the recipient both as the source names them and as the destination
would; and finding all this out reads the source only.
"""
from __future__ import annotations

import csv
from collections.abc import Iterator
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

import httpx
import pytest
import yaml
from typer.testing import CliRunner

from migrator.auth.ms_auth import MSTokenProvider
from migrator.cli import app
from migrator.config import Config, GoogleWorkspaceSourceConfig, UserMapping
from migrator.connectors import google as google_connector
from migrator.connectors.base import BaseSource, CalendarRef, SourceEvent
from migrator.connectors.google import GoogleWorkspaceSource
from migrator.context import JobContext
from migrator.invites import (
    CANCELLATION,
    INVITATION,
    NO_START,
    NOT_ORGANIZER,
    ORGANIZER_UNKNOWN,
    PAST,
    UPDATE,
    InviteReport,
    Recipient,
    internal_domains,
)
from migrator.microsoft import graph_client
from migrator.orchestrator import Orchestrator
from migrator.state.db import session_scope
from migrator.state.models import ItemMap, SyncCursor

ALICE = UserMapping(source_id="alice@old.example", dest_id="alice@new.example")
BOB = UserMapping(source_id="bob@old.example", dest_id="bob@new.example")

try:
    ZoneInfo("America/New_York")
    _HAS_ZONES = True
except Exception:  # noqa: BLE001 - no time zone database on this machine
    _HAS_ZONES = False
_NEEDS_ZONES = pytest.mark.skipif(not _HAS_ZONES, reason="no time zone database installed")

# "Upcoming" is measured from here in every test that does not say otherwise.
NOW = datetime(2026, 6, 1, 12, 0, tzinfo=UTC)
SOON = "2026-07-01T15:00:00.0000000"  # the way Graph writes a UTC start
BEFORE = "2026-05-01T15:00:00.0000000"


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


def _event(
    eid: str,
    *addresses: str,
    start: str | dict[str, str] | None = SOON,
    organizer: bool | None = True,
    recurrence: dict[str, Any] | None = None,
    **kw: Any,
) -> SourceEvent:
    """An upcoming meeting the calendar's user organises, unless said otherwise."""
    body: dict[str, Any] = {"subject": eid}
    if start is not None:
        body["start"] = start if isinstance(start, dict) else {"dateTime": start, "timeZone": "UTC"}
    if addresses:
        body["attendees"] = _attendees(*addresses)
    if recurrence is not None:
        body["recurrence"] = recurrence
    return SourceEvent(
        source_id=eid, graph_body=body, subject=f"Subject of {eid}", is_organizer=organizer, **kw
    )


def _cancelled(eid: str, **kw: Any) -> SourceEvent:
    return SourceEvent(source_id=eid, graph_body={}, is_cancelled=True, **kw)


def _series(range_: dict[str, Any], **pattern: Any) -> dict[str, Any]:
    return {"pattern": {"type": "weekly", "interval": 1, **pattern}, "range": range_}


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


def _report(config: Config | None = None, *domains: str, **kw: Any) -> InviteReport:
    kw.setdefault("after", NOW)
    return InviteReport(config or _config(), domains, **kw)


def _collect(
    events: list[SourceEvent],
    user: UserMapping = ALICE,
    report: InviteReport | None = None,
    config: Config | None = None,
    **kw: Any,
) -> InviteReport:
    config = config or _config()
    report = report or _report(config, **kw)
    src = _Src({user.source_id: {"Calendar": events}})
    report.collect(JobContext(user, src, None, "whatif", config))
    return report


def _numbers(report: InviteReport, kind: str = INVITATION) -> tuple[int, int, int, int]:
    c = report.by_kind[kind]
    return c.events, c.emails, c.internal, c.external


def _rows(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8", newline="") as fh:
        return list(csv.DictReader(fh))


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


def test_recipients_keep_the_source_address_next_to_the_one_the_job_would_send_to() -> None:
    body = {"attendees": _attendees(
        "Bob@Old.example",  # a mapped account: rewritten to its destination
        "carol@old.example",  # not mapped, but in a domain of ours: sent as it is
        "pat@partner.example",
    )}
    assert _report().recipients(body, ALICE) == [
        Recipient(source="Bob@Old.example", dest="bob@new.example", external=False),
        Recipient(source="carol@old.example", dest="carol@old.example", external=False),
        Recipient(source="pat@partner.example", dest="pat@partner.example", external=True),
    ]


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
    by_hand = _report(cfg, "alias.example")
    assert _numbers(_collect(events, report=by_hand, config=cfg)) == (1, 2, 1, 1)
    assert by_hand.external_domains == {"eu.new.example": 1}


def test_malformed_attendees_are_passed_over() -> None:
    event = _event("e1")
    event.graph_body["attendees"] = [
        {"type": "required"},
        {"emailAddress": {}},
        {"emailAddress": {"address": "  "}},
        {"emailAddress": {"address": None}},
        "not-a-dict",
        {"emailAddress": {"address": "/o=ExchangeLabs/cn=Recipients/cn=old"}},
    ]
    report = _collect([event])
    # The X.500 address is one Exchange would still try: counted, under no domain.
    assert _numbers(report) == (1, 1, 0, 1)
    assert report.external_domains == {"(no domain)": 1}
    nobody = _event("e2")
    nobody.graph_body["attendees"] = None
    assert _numbers(_collect([nobody])) == (0, 0, 0, 0)


# ── which events are counted ──────────────────────────────────────────────────


def test_only_upcoming_meetings_the_user_organises_are_counted() -> None:
    report = _collect([
        _event("mine", "bob@old.example", "pat@partner.example"),
        _event("over", "pat@partner.example", start=BEFORE),
        _event("invited", "bob@old.example", "pat@partner.example", organizer=False),
        _event("invited-and-over", "pat@partner.example", organizer=False, start=BEFORE),
        _event("who-knows", "pat@partner.example", organizer=None),
        _event("timeless", "pat@partner.example", start=None),
        _event("appointment"),  # no attendees: nobody to invite, nothing to leave out
        _event("alone", "alice@old.example"),  # only the owner
        _cancelled("gone"),  # never created
    ])
    assert _numbers(report) == (1, 2, 1, 1)
    assert report.left_out == {PAST: 1, NOT_ORGANIZER: 2, ORGANIZER_UNKNOWN: 1, NO_START: 1}
    assert report.events_read == 9
    # What the calendar job would send as it is today is kept next to it.
    everything = report.everything
    assert (everything.events, everything.emails, everything.external) == (6, 8, 6)


def test_all_events_counts_whatever_the_calendar_job_creates() -> None:
    report = _collect(
        [
            _event("mine", "bob@old.example", "pat@partner.example"),
            _event("over", "pat@partner.example", start=BEFORE),
            _event("invited", "bob@old.example", organizer=False),
            _event("who-knows", "pat@partner.example", organizer=None, start=None),
        ],
        all_events=True,
    )
    assert _numbers(report) == (4, 5, 2, 3)
    assert report.left_out == {}
    assert report.everything.emails == report.total.emails == 5


@pytest.mark.parametrize(
    ("start", "counted"),
    [
        ("2026-06-01T12:00:00.0000000", True),  # at the moment itself
        ("2026-06-01T11:59:59.0000000", False),
        ("2026-06-01T08:30:00-04:00", True),  # Google: the offset is in the value
        ("2026-06-01T07:59:00-04:00", False),
        ("2026-06-01T12:30:00Z", True),
        pytest.param(
            {"dateTime": "2026-06-01T08:30:00", "timeZone": "America/New_York"}, True,
            marks=_NEEDS_ZONES,
        ),
        pytest.param(
            {"dateTime": "2026-06-01T07:30:00", "timeZone": "America/New_York"}, False,
            marks=_NEEDS_ZONES,
        ),
        # A zone name that cannot be resolved is read as UTC rather than dropped.
        ({"dateTime": "2026-06-01T12:30:00", "timeZone": "No Such Standard Time"}, True),
        ({"dateTime": "2026-06-02T00:00:00", "timeZone": "UTC"}, True),  # all-day, tomorrow
        ({"dateTime": "not a time", "timeZone": "UTC"}, False),
    ],
)
def test_upcoming_is_the_start_measured_in_utc(start: Any, counted: bool) -> None:
    report = _collect([_event("e1", "pat@partner.example", start=start)])
    assert report.total.events == int(counted)


def test_after_moves_the_moment_upcoming_is_measured_from() -> None:
    events = [_event("e1", "pat@partner.example", start="2026-08-15T09:00:00.0000000")]
    assert _collect(events, after=datetime(2026, 8, 15, 9, 0, tzinfo=UTC)).total.events == 1
    # Without an offset it is taken as UTC, like the starts it is compared with.
    late = _collect(events, after=datetime(2026, 9, 1))
    assert late.total.events == 0 and late.left_out == {PAST: 1}
    assert late.after == datetime(2026, 9, 1, tzinfo=UTC)
    # Not given: now.
    assert abs((InviteReport(_config()).after - datetime.now(UTC)).total_seconds()) < 60


@pytest.mark.parametrize(
    ("recurrence", "counted"),
    [
        (_series({"type": "noEnd", "startDate": "2024-01-08"}), True),
        (_series({"type": "endDate", "startDate": "2024-01-08", "endDate": "2026-12-31"}), True),
        (_series({"type": "endDate", "startDate": "2024-01-08", "endDate": "2026-05-29"}), False),
        # Ends today: still a day of it left somewhere.
        (_series({"type": "endDate", "startDate": "2024-01-08", "endDate": "2026-06-01"}), True),
        # Ten weekly occurrences from January 2024 are long over...
        (_series({"type": "numbered", "startDate": "2024-01-08", "numberOfOccurrences": 10}),
         False),
        # ...ten on three days a week even sooner...
        (
            _series(
                {"type": "numbered", "startDate": "2024-01-08", "numberOfOccurrences": 10},
                daysOfWeek=["monday", "wednesday", "friday"],
            ),
            False,
        ),
        # ...but 200 of them, or ten yearly ones, are still running.
        (_series({"type": "numbered", "startDate": "2024-01-08", "numberOfOccurrences": 200}),
         True),
        (
            _series(
                {"type": "numbered", "startDate": "2024-01-08", "numberOfOccurrences": 10},
                type="absoluteYearly",
            ),
            True,
        ),
        # A range that cannot be read is taken to go on: better counted than missed.
        (_series({"type": "numbered", "startDate": "2024-01-08"}), True),
        (_series({"type": "endDate", "startDate": "2024-01-08", "endDate": "soon"}), True),
        ({"pattern": None, "range": None}, True),
    ],
)
def test_a_series_is_upcoming_while_it_can_still_have_an_occurrence(
    recurrence: dict[str, Any], counted: bool
) -> None:
    started = "2024-01-08T10:00:00.0000000"  # long before "now"
    report = _collect([_event("s1", "pat@partner.example", start=started, recurrence=recurrence)])
    assert report.total.events == int(counted)
    assert report.left_out == ({} if counted else {PAST: 1})


def test_a_meeting_is_counted_in_its_organizers_calendar_only() -> None:
    cfg = _config()
    people = ("alice@old.example", "bob@old.example", "pat@partner.example")
    copies = [(ALICE, True), (BOB, False)]  # Alice organised it; Bob was invited

    report = _report(cfg)
    for user, organizer in copies:
        _collect([_event("m1", *people, organizer=organizer)], user, report, cfg)
    assert _numbers(report) == (1, 2, 1, 1)
    assert {name: c.emails for name, c in report.by_user.items()} == {
        "alice@old.example": 2, "bob@old.example": 0,
    }
    assert report.senders == {
        "alice@old.example": "alice@new.example", "bob@old.example": "bob@new.example",
    }

    # The calendar job creates both copies, and each one sends.
    everything = _report(cfg, all_events=True)
    for user, organizer in copies:
        _collect([_event("m1", *people, organizer=organizer)], user, everything, cfg)
    assert _numbers(everything) == (2, 4, 2, 2)
    assert everything.external_domains == {"partner.example": 2}


def test_every_calendar_of_the_user_is_read_from_the_start() -> None:
    cfg = _config()
    report = _report(cfg)
    src = _Src({"alice@old.example": {
        "Calendar": [_event("e1", "pat@partner.example")],
        "Team": [_event("e2", "bob@old.example"), _event("e3", "sam@vendor.example")],
    }})
    ctx = JobContext(ALICE, src, None, "whatif", cfg)
    report.collect(ctx)
    assert _numbers(report) == (3, 3, 1, 2)
    assert src.asked_since == [None, None]  # the whole calendar, never a delta
    assert ctx.progress.completed == 3  # and the user's progress row moves


def test_a_calendar_that_belongs_to_someone_else_is_not_read() -> None:
    class _WithBobs(_Src):
        def list_calendars(self, user: UserMapping) -> list[CalendarRef]:
            return [
                CalendarRef("Calendar", "Calendar", primary=True),
                CalendarRef("Bob", "Bob", shared=True),
            ]

    cfg = _config()
    report = _report(cfg, all_events=True)  # even when everything is asked for
    src = _WithBobs({"alice@old.example": {
        "Calendar": [_event("e1", "pat@partner.example")],
        "Bob": [_event("b1", "pat@partner.example"), _event("b2", "sam@vendor.example")],
    }})
    report.collect(JobContext(ALICE, src, None, "whatif", cfg))
    # The calendar job does not migrate it, so nothing in it can send anything.
    assert _numbers(report) == (1, 1, 0, 1)
    assert (report.events_read, report.calendars_skipped) == (1, 1)
    assert src.asked_since == [None]


def test_a_user_with_nothing_to_send_is_still_in_the_report() -> None:
    report = _collect([_event("appointment")])
    assert {n: c.emails for n, c in report.by_user.items()} == {"alice@old.example": 0}


def test_changed_and_deleted_occurrences_are_counted_apart_from_invitations() -> None:
    weekly = _series({"type": "noEnd", "startDate": "2026-01-06"})
    report = _collect([
        # Listed before its series: the listing promises no order.
        _event("moved", "bob@old.example", "pat@partner.example", "new@vendor.example",
               master_source_id="series", original_start="2026-06-09T09:00:00+00:00"),
        _event("series", "bob@old.example", "pat@partner.example",
               start="2026-01-06T09:00:00.0000000", recurrence=weekly),
        # A deleted occurrence is a stub: no organizer, no attendees of its own.
        _cancelled("dropped", master_source_id="series", original_start="2026-06-16"),
        # Occurrences that are over send nothing now.
        _cancelled("dropped-in-march", master_source_id="series", original_start="2026-03-17"),
        _event("moved-in-march", "bob@old.example", start="2026-03-10T11:00:00.0000000",
               master_source_id="series", original_start="2026-03-10T09:00:00+00:00"),
    ])
    assert _numbers(report, INVITATION) == (1, 2, 1, 1)
    # The update goes to the occurrence's own attendees...
    assert _numbers(report, UPDATE) == (1, 3, 1, 2)
    # ...and the cancellation to the series'.
    assert _numbers(report, CANCELLATION) == (1, 2, 1, 1)
    total = report.total
    assert (total.events, total.emails, total.internal, total.external) == (3, 7, 3, 4)
    assert report.by_user["alice@old.example"].emails == 7
    assert report.left_out == {PAST: 2}
    assert report.everything.emails == 7 + 2 + 1


def test_occurrences_of_a_series_someone_else_organised_are_left_out() -> None:
    report = _collect([
        _event("series", "pat@partner.example", organizer=False,
               recurrence=_series({"type": "noEnd", "startDate": "2026-01-06"})),
        _cancelled("dropped", master_source_id="series", original_start="2026-06-16"),
        _event("moved", "pat@partner.example", organizer=False,
               master_source_id="series", original_start="2026-06-09T09:00:00+00:00"),
    ])
    assert report.total.emails == 0
    assert report.left_out == {NOT_ORGANIZER: 3}


def test_an_occurrence_the_job_cannot_place_sends_nothing() -> None:
    report = _collect(
        [
            _event("series", "pat@partner.example"),
            _cancelled("cancelled-series"),
            # Its series is not in the listing, or was itself cancelled: the job
            # fails the item before it calls Graph.
            _event("orphan", "pat@partner.example", master_source_id="missing",
                   original_start="2026-07-10"),
            _cancelled("orphan-2", master_source_id="cancelled-series",
                       original_start="2026-07-10"),
            # No original start to find the occurrence by.
            _event("unplaced", "pat@partner.example", master_source_id="series"),
        ],
        all_events=True,
    )
    assert _numbers(report, INVITATION) == (1, 1, 0, 1)
    assert report.total.emails == report.everything.emails == 1 and report.events_read == 5


def test_a_source_without_calendars_is_refused() -> None:
    class _MailOnly(BaseSource):
        capabilities = {"mail"}

    cfg = _config()
    with pytest.raises(RuntimeError, match="does not support the 'calendar' workload"):
        _report(cfg).collect(JobContext(ALICE, _MailOnly(), None, "whatif", cfg))


# ── the detail file ───────────────────────────────────────────────────────────


def test_detail_csv_has_a_row_per_email_with_both_ends_under_both_names(tmp_path: Path) -> None:
    cfg = _config()
    out = tmp_path / "invites_manifest.csv"
    with _report(cfg, detail=out) as report:
        _collect(
            [
                _event("m1", "Bob@old.example", "pat@partner.example",
                       recurrence=_series({"type": "noEnd", "startDate": "2026-07-01"})),
                _event("appointment"),
                _event("over", "pat@partner.example", start=BEFORE),  # not counted: no row
                _cancelled("x1", master_source_id="m1", original_start="2026-07-08T15:00:00Z"),
            ],
            report=report, config=cfg,
        )
    invitation = {
        "sender_source": "alice@old.example", "sender_dest": "alice@new.example",
        "kind": "invitation", "subject": "Subject of m1", "start_utc": "2026-07-01 15:00",
        "recurring": "yes", "calendar": "Calendar", "event_id": "m1",
    }
    # A deleted occurrence has no subject of its own: the row says which meeting.
    cancellation = invitation | {
        "kind": "cancellation", "start_utc": "2026-07-08 15:00", "recurring": "no",
        "event_id": "x1",
    }
    to_bob = {
        "recipient_source": "Bob@old.example", "recipient_dest": "bob@new.example",
        "recipient_type": "internal",
    }
    to_pat = {
        "recipient_source": "pat@partner.example", "recipient_dest": "pat@partner.example",
        "recipient_type": "external",
    }
    rows = _rows(out)
    assert rows == [
        invitation | to_bob, invitation | to_pat, cancellation | to_bob, cancellation | to_pat,
    ]
    # One row is one email: the file adds up to the totals that are printed.
    assert len(rows) == report.total.emails == 4
    assert sum(r["recipient_type"] == "external" for r in rows) == report.total.external == 2


def test_detail_csv_keeps_each_senders_rows_together(tmp_path: Path) -> None:
    cfg = _config()
    out = tmp_path / "invites_manifest.csv"
    with _report(cfg, detail=out) as report:
        for user in (BOB, ALICE):
            _collect(
                [_event("a", "pat@partner.example", "sam@vendor.example"),
                 _event("b", "pat@partner.example")],
                user, report, cfg,
            )
    assert [(r["sender_source"], r["sender_dest"]) for r in _rows(out)] == (
        [("bob@old.example", "bob@new.example")] * 3
        + [("alice@old.example", "alice@new.example")] * 3
    )


def test_detail_csv_cells_cannot_be_read_as_formulas(tmp_path: Path) -> None:
    cfg = _config()
    out = tmp_path / "invites_manifest.csv"
    with _report(cfg, detail=out) as report:
        event = _event("e1", "pat@partner.example")
        event.subject = '=HYPERLINK("https://evil.example","Budget")'
        src = _Src({"alice@old.example": {"+Plans": [event]}})
        report.collect(JobContext(ALICE, src, None, "whatif", cfg))
    (row,) = _rows(out)
    assert row["subject"] == "'=HYPERLINK(\"https://evil.example\",\"Budget\")"
    assert row["calendar"] == "'+Plans"
    assert row["recipient_source"] == "pat@partner.example"  # ordinary text is untouched


def test_what_was_read_before_a_listing_failed_is_kept(tmp_path: Path) -> None:
    class _Breaks(_Src):
        def iter_events(
            self, user: UserMapping, cal: CalendarRef, since: str | None
        ) -> Iterator[SourceEvent]:
            yield _event("e1", "pat@partner.example")
            raise RuntimeError("calendar unavailable")

    cfg = _config()
    out = tmp_path / "invites_manifest.csv"
    with _report(cfg, detail=out) as report:
        with pytest.raises(RuntimeError, match="calendar unavailable"):
            report.collect(JobContext(ALICE, _Breaks({ALICE.source_id: {"C": []}}), None,
                                      "whatif", cfg))
    assert report.total.emails == 1 and len(_rows(out)) == 1


# ── what the sources say about the organizer ──────────────────────────────────


def test_google_tells_the_users_own_meetings_from_invitations(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    calendars = [
        {"id": "alice@old.example", "summary": "Alice", "primary": True},
        {"id": "team@group.calendar.google.com", "summary": "Team"},
        {"id": "contacts@group.v.calendar.google.com", "summary": "Birthdays"},
    ]
    start = {"dateTime": "2026-07-01T10:00:00-04:00", "timeZone": "America/New_York"}

    def event(eid: str, **fields: Any) -> dict[str, Any]:
        return {"id": eid, "summary": eid, "start": start, "end": start, **fields}

    team = {"email": "team@group.calendar.google.com", "self": True}
    events = {
        "alice@old.example": [
            event("mine", organizer={"email": "alice@old.example", "self": True}),
            # Put on her calendar by an assistant: still hers.
            event("by-assistant", organizer={"email": "alice@old.example", "self": True},
                  creator={"email": "assistant@old.example"}),
            event("invited", organizer={"email": "bob@old.example"}),
            {"id": "dropped", "status": "cancelled", "recurringEventId": "mine",
             "originalStartTime": {"dateTime": "2026-07-08T10:00:00-04:00"}},
        ],
        # On any other calendar the organizer is the calendar itself.
        "team@group.calendar.google.com": [
            event("hers", organizer=team, creator={"email": "Alice@Old.example"}),
            event("a-colleagues", organizer=team, creator={"email": "bob@old.example"}),
            event("nobodys", organizer=team),
            event("invited-there", organizer={"email": "pat@partner.example"}),
        ],
    }
    monkeypatch.setattr(google_connector, "list_calendars", lambda cfg, email: calendars)
    monkeypatch.setattr(
        google_connector, "iter_events", lambda cfg, email, cal_id, since: (events[cal_id], "tok")
    )
    src = GoogleWorkspaceSource(
        GoogleWorkspaceSourceConfig(service_account_key_file=Path("k.json"), admin_email="a@x"),
        "categories",
    )

    refs = src.list_calendars(ALICE)
    assert [(c.cal_id, c.primary) for c in refs] == [
        ("alice@old.example", True), ("team@group.calendar.google.com", False),
    ]
    found = {e.source_id: e.is_organizer for c in refs for e in src.iter_events(ALICE, c, None)}
    assert found == {
        "mine": True, "by-assistant": True, "invited": False, "dropped": None,
        "hers": True, "a-colleagues": False, "nobodys": False, "invited-there": False,
    }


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
        "alice@old.example": {"Calendar": [
            _event("e1", "bob@old.example", "p@partner.example"),
            _event("old", "p@partner.example", start=BEFORE),
        ]},
        "bob@old.example": {"Calendar": [_event("e2", "q@partner.example")]},
    })
    monkeypatch.setattr(orch, "_build_source", lambda: src)

    report = orch.whatif_invites(after=NOW)

    assert report.failed_users == 0
    assert _numbers(report) == (2, 3, 1, 2)
    assert report.left_out == {PAST: 1} and report.detail is None
    assert _numbers(orch.whatif_invites(all_events=True)) == (3, 4, 1, 3)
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
        report = orch.whatif_invites(detail=tmp_path / "invites_manifest.csv", after=NOW)

    assert report.failed_users == 1
    assert _numbers(report) == (1, 1, 0, 1)  # what could be read is still counted
    only_alice = orch.whatif_invites([ALICE], after=NOW)
    assert only_alice.failed_users == 0 and list(only_alice.by_user) == ["alice@old.example"]


# ── the command, against a Microsoft 365 source tenant ────────────────────────


def _graph_attendee(address: str) -> dict[str, Any]:
    return {
        "type": "required", "status": {"response": "none"},
        "emailAddress": {"name": address.split("@")[0], "address": address},
    }


def _graph_event(eid: str, subject: str, start: str, *attendees: str, **fields: Any) -> dict:
    return {
        "id": eid, "subject": subject, "changeKey": f"k-{eid}", "isCancelled": False,
        "isOrganizer": True, "type": "singleInstance",
        "start": {"dateTime": start, "timeZone": "UTC"},
        "end": {"dateTime": start, "timeZone": "UTC"},
        "attendees": [_graph_attendee(a) for a in attendees],
        **fields,
    }


_REVIEW = ("bob@old.example", "pat@partner.example", "sam@vendor.example")
# calendars of each source account: {account: {calendar id: (owner, [events])}}
_SOURCE: dict[str, dict[str, tuple[str, list[dict[str, Any]]]]] = {
    "alice@old.example": {
        "cal": ("Alice@Old.example", [
            _graph_event("A1", "Quarterly review", "2099-03-01T15:00:00.0000000", *_REVIEW),
            _graph_event("A2", "Dentist", "2099-03-02T09:00:00.0000000"),
            _graph_event("A3", "Called off", "2099-03-03T09:00:00.0000000",
                         "pat@partner.example", isCancelled=True),
            _graph_event("A4", "Kickoff, long ago", "2001-05-01T15:00:00.0000000",
                         "pat@partner.example"),
            _graph_event(
                "A5", "Weekly sync", "2020-01-06T10:00:00.0000000", "bob@old.example",
                type="seriesMaster",
                recurrence={
                    "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["monday"]},
                    "range": {"type": "noEnd", "startDate": "2020-01-06",
                              "endDate": "0001-01-01"},
                },
            ),
        ]),
        # Bob shared his calendar with her: what he organised there is not hers,
        # although Graph reports isOrganizer for the calendar's owner.
        "shared": ("bob@old.example", [
            _graph_event("S1", "Bob's offsite", "2099-04-01T15:00:00.0000000",
                         "pat@partner.example"),
        ]),
    },
    "bob@old.example": {
        "cal": ("bob@old.example", [
            # Bob's own copy of Alice's meeting: he is listed on it himself.
            _graph_event("B1", "Quarterly review", "2099-03-01T15:00:00.0000000",
                         "alice@old.example", *_REVIEW, isOrganizer=False),
            _graph_event("B2", "Bob's offsite", "2099-04-01T15:00:00.0000000",
                         "pat@partner.example"),
        ]),
    },
}


def _source_tenant(req: httpx.Request) -> httpx.Response:
    assert req.method == "GET", "the source is only ever read"
    assert req.url.host == "graph.microsoft.com", "the destination is never contacted"
    if req.url.path == "/v1.0/users":  # sign-in names like the one that was not found
        return httpx.Response(200, json={"value": []})
    parts = req.url.path.removeprefix("/v1.0/users/").split("/")
    name = parts[0].removeprefix("id-")
    if name not in _SOURCE:
        return httpx.Response(404, json={"error": {
            "code": "Request_ResourceNotFound", "message": f"Resource '{name}' does not exist.",
        }})
    if len(parts) == 1:
        return httpx.Response(200, json={"id": f"id-{name}", "userPrincipalName": name})
    if parts[1:] == ["calendars"]:
        return httpx.Response(200, json={"value": [
            {"id": cal_id, "name": cal_id, "isDefaultCalendar": cal_id == "cal",
             "owner": {"name": owner, "address": owner}}
            for cal_id, (owner, _) in _SOURCE[name].items()
        ]})
    if len(parts) == 4 and parts[1] == "calendars" and parts[3] == "events":
        events = _SOURCE[name][parts[2]][1]
        if req.url.params.get("$count") == "true":
            return httpx.Response(200, json={"@odata.count": len(events), "value": []})
        return httpx.Response(200, json={"value": events})
    raise AssertionError(f"unexpected request {req.method} {req.url}")


def _run_command(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    *args: str,
    users: tuple[str, ...] = ("alice", "bob"),
    source: dict[str, Any] | None = None,
    invitations: str | None = None,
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
        "workloads": {"calendar": {
            "concurrency": 1,  # one user after the other
            **({"invitations": invitations} if invitations else {}),
        }},
    }), encoding="utf-8")
    result = CliRunner().invoke(
        app, ["whatif-invites", "--config", str(config), *args], env={"COLUMNS": "400"}
    )
    return result.exit_code, " ".join(result.output.split())


def test_the_command_counts_upcoming_meetings_of_their_organizer_and_saves_them(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(tmp_path, monkeypatch)

    assert code == 0
    # Alice: the review (bob, pat, sam) and the weekly sync (bob). Bob: his offsite (pat).
    assert (
        "Upcoming meetings that the migrated users organise would send 5 invitation email(s), "
        "3 of them to external addresses." in out
    )
    # The calendar Bob shared with Alice is his: it is not migrated with her
    # mailbox, so it is not read.
    assert "7 event(s) read in the calendars of 2 user(s)" in out
    assert "1 calendar(s) on their lists belong to someone else and were not read" in out
    assert "Counted: meetings the user organises that start on or after 20" in out
    # Her kickoff is over; the review in Bob's calendar is Alice's meeting.
    assert "Not counted, of the events with attendees: 1 in the past, 1 organised by" in out
    # As the workload is set by default, none of it is sent.
    assert (
        "The calendar workload is set to invite nobody (workloads.calendar.invitations: none): "
        "it migrates every event as an appointment, so a run sends none of these emails. Set "
        "to `all` it would create every event with its attendees and send 9 email(s), 6 of "
        "them external (--all-events lists those)." in out
    )
    assert "Creates a meeting with attendees: invitation 3 5 2 3" in out
    assert "alice@old.example alice@new.example 2 4 2 2" in out
    assert "bob@old.example bob@new.example 1 1 0 1" in out
    assert "External emails by domain: partner.example 2, vendor.example 1" in out
    assert "every address in new.example, old.example." in out
    assert "update (at most)" not in out  # nothing of the kind here: no empty rows
    assert "Saved to invites_manifest.csv: 5 row(s), one per email" in out

    rows = _rows(tmp_path / "invites_manifest.csv")
    assert [
        (r["sender_source"], r["sender_dest"], r["subject"], r["recipient_source"],
         r["recipient_dest"], r["recipient_type"])
        for r in rows
    ] == [
        ("alice@old.example", "alice@new.example", "Quarterly review",
         "bob@old.example", "bob@new.example", "internal"),
        ("alice@old.example", "alice@new.example", "Quarterly review",
         "pat@partner.example", "pat@partner.example", "external"),
        ("alice@old.example", "alice@new.example", "Quarterly review",
         "sam@vendor.example", "sam@vendor.example", "external"),
        ("alice@old.example", "alice@new.example", "Weekly sync",
         "bob@old.example", "bob@new.example", "internal"),
        ("bob@old.example", "bob@new.example", "Bob's offsite",
         "pat@partner.example", "pat@partner.example", "external"),
    ]
    assert [(r["start_utc"], r["recurring"]) for r in rows[2:4]] == [
        ("2099-03-01 15:00", "no"), ("2020-01-06 10:00", "yes"),
    ]


def test_all_events_counts_what_the_calendar_workload_would_send_today(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(tmp_path, monkeypatch, "--all-events")
    assert code == 0
    assert (
        "A calendar pass that invites everybody would send 9 invitation email(s), 6 of them "
        "to external" in out
    )
    assert "is created, and sent, once for each of them" in out
    assert "Not counted" not in out and "does not make this selection" not in out
    assert "so a run sends none of these emails." in out and "Set to `all`" not in out
    assert "Saved to invites_manifest.csv: 9 row(s), one per email" in out
    assert len(_rows(tmp_path / "invites_manifest.csv")) == 9


def test_the_command_says_so_when_the_calendar_workload_is_set_to_invite_everybody(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(tmp_path, monkeypatch, invitations="all")
    assert code == 0
    assert "would send 5 invitation email(s), 3 of them to external addresses." in out
    assert (
        "The calendar workload does not make this selection. With "
        "workloads.calendar.invitations: all it creates every event with its attendees, which "
        "sends 9 email(s), 6 of them external (--all-events lists those)." in out
    )
    assert "invite nobody" not in out

    code, out = _run_command(tmp_path, monkeypatch, "--all-events", invitations="all")
    assert code == 0
    assert "A calendar pass that invites everybody would send 9 invitation email(s)" in out
    assert "invite nobody" not in out and "does not make this selection" not in out


def test_the_command_takes_one_user_an_output_path_a_date_and_domains_of_your_own(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    out_file = tmp_path / "pilot_manifest.csv"
    code, out = _run_command(
        tmp_path, monkeypatch,
        "--user", "alice@old.example", "-o", str(out_file), "-d", "vendor.example",
        "--after", "2099-03-02",
    )
    assert code == 0
    # After the review: only the weekly sync still has occurrences.
    assert "would send 1 invitation email(s), 0 of them to external" in out
    assert "start on or after 2099-03-02 00:00 UTC" in out
    assert "Not counted, of the events with attendees: 2 in the past." in out
    assert "every address in new.example, old.example, vendor.example." in out
    assert out_file.exists() and not (tmp_path / "invites_manifest.csv").exists()


def test_an_account_that_cannot_be_read_makes_the_numbers_a_lower_bound(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    code, out = _run_command(tmp_path, monkeypatch, users=("alice", "carol"))
    assert code == 1
    assert "would send 4 invitation email(s), 2 of them to external" in out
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
