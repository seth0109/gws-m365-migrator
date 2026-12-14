"""`migrator dedupe-calendar`: taking duplicate events out of destination
calendars without anybody being notified.

It runs against a stateful model of a destination tenant behind a real
`GraphClient`, so every request is checked: which mailbox, which `$select`,
and above all what is deleted. The model fails the test on a DELETE of an
event that has invitees, of a series with a changed occurrence that has, and
of a series whose occurrences were not asked for first — and on any write that
is not the DELETE of an event.

Covered: what makes two events the same, which copies always stay (invitees,
a record in the state database), the calendars that are not read, a listing
that returns one event twice, an event that changes or goes between the
listing and the delete, a refused delete, an unreadable mailbox, and the
command's output and exit code.
"""
from __future__ import annotations

import csv
from pathlib import Path
from typing import Any

import httpx
import pytest
import yaml
from typer.testing import CliRunner

from migrator import dedupe_calendar as dc
from migrator.auth.ms_auth import MSTokenProvider
from migrator.cli import app
from migrator.config import Config, UserMapping
from migrator.microsoft import graph_client
from migrator.microsoft.calendar import LISTED_EVENT_PROPERTIES
from migrator.microsoft.graph_client import GraphClient
from migrator.state.db import init_db, recorded_event_ids, session_scope, upsert_item

HOST = "graph.microsoft.us"
GRAPH = f"https://{HOST}/v1.0"
ADAM, BEA = "adam@dst.example", "bea@dst.example"
CAROL = {"type": "required", "emailAddress": {"address": "carol@other.example"}}
WEEKLY = {
    "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["tuesday"]},
    "range": {"type": "noEnd", "startDate": "2026-11-03"},
}


class _Tokens:
    graph_base = GRAPH

    def get_token(self, scope: str | None = None) -> str:
        return "tok"


def _error(status: int, code: str) -> httpx.Response:
    return httpx.Response(status, json={"error": {"code": code, "message": code}})


class _Tenant:
    """A destination tenant: accounts, their calendars and events."""

    def __init__(self) -> None:
        self.accounts: dict[str, str] = {}  # sign-in name -> object id
        self.calendars: dict[str, dict[str, dict[str, Any]]] = {}
        self.events: dict[str, dict[str, dict[str, Any]]] = {}
        self.deleted: list[tuple[str, str]] = []  # (account id, event id)
        self.refuse_deletes: set[str] = set()  # event ids whose delete is a 403
        self.unreadable: set[str] = set()  # account ids whose calendars cannot be listed
        self.vanishing: set[str] = set()  # event ids that are gone once listed
        self.invited_later: set[str] = set()  # event ids that get an invitee once listed
        self.no_expand = False  # the request for a series' occurrences is a 400
        self.expanded: set[str] = set()  # series whose occurrences were asked for
        self.page: int | None = None  # events to a page (None: all on one)
        self.overlap = False  # a page starts with the last event of the one before
        self.requests: list[httpx.Request] = []

    # -- building ----------------------------------------------------------- #
    def account(self, name: str) -> str:
        oid = f"oid-{name.split('@')[0]}"
        self.accounts[name] = oid
        self.calendars[oid] = {}
        self.events[oid] = {}
        self.calendar(oid, "C-main", "Calendar", default=True)
        return oid

    def calendar(
        self, oid: str, calendar_id: str, name: str, *, owner: str | None = None,
        default: bool = False, can_edit: bool = True,
    ) -> str:
        mine = next(n for n, o in self.accounts.items() if o == oid)
        self.calendars[oid][calendar_id] = {
            "id": calendar_id, "name": name, "owner": {"address": owner or mine},
            "isDefaultCalendar": default, "canEdit": can_edit, "color": "never asked for",
        }
        return calendar_id

    def event(
        self,
        oid: str,
        event_id: str,
        calendar: str = "C-main",
        *,
        subject: str | None = "Budget review",
        start: str = "2026-11-03T15:00:00.0000000",
        end: str = "2026-11-03T16:00:00.0000000",
        created: str = "2026-12-01T10:00:00Z",
        attendees: tuple[dict[str, Any], ...] = (),
        organizer: str | None = None,
        all_day: bool = False,
        recurrence: dict[str, Any] | None = None,
        location: str = "Room 4",
        preview: str = "Numbers for the fourth quarter",
        exceptions: tuple[tuple[dict[str, Any], ...], ...] = (),
    ) -> str:
        mine = next(n for n, o in self.accounts.items() if o == oid)
        self.events[oid][event_id] = {
            "id": event_id, "subject": subject,
            "start": {"dateTime": start, "timeZone": "UTC"},
            "end": {"dateTime": end, "timeZone": "UTC"},
            "isAllDay": all_day,
            "type": "seriesMaster" if recurrence else "singleInstance",
            "recurrence": recurrence,
            "location": {"displayName": location},
            "bodyPreview": preview,
            "attendees": list(attendees),
            "organizer": {"emailAddress": {"address": organizer or mine}},
            "isOrganizer": organizer in (None, mine),
            "createdDateTime": created,
            "iCalUId": f"uid-{event_id}",
            "body": {"content": "never asked for"},
            "_calendar": calendar,
            # One entry for each changed occurrence: who is on it.
            "_exceptions": [list(people) for people in exceptions],
        }
        return event_id

    def held(self, oid: str, calendar: str = "C-main") -> list[str]:
        return sorted(e["id"] for e in self.events[oid].values() if e["_calendar"] == calendar)

    def writes(self) -> list[str]:
        return [f"{r.method} {r.url.path}" for r in self.requests if r.method != "GET"]

    def asked(self, fragment: str) -> list[httpx.Request]:
        return [r for r in self.requests if fragment in r.url.path]

    # -- answering ---------------------------------------------------------- #
    def __call__(self, req: httpx.Request) -> httpx.Response:
        self.requests.append(req)
        assert req.url.host == HOST, f"request left the destination cloud: {req.url}"
        assert req.headers["Authorization"] == "Bearer tok"
        # Start and end are compared as Graph lists them without this header: in UTC.
        assert "Prefer" not in req.headers
        parts = req.url.path.removeprefix("/v1.0/").split("/")
        assert parts[0] == "users", req.url
        if len(parts) == 1:  # the look for similar sign-in names after a 404
            return httpx.Response(200, json={"value": []})
        oid = parts[1] if parts[1] in self.events else self.accounts.get(parts[1])
        if oid is None:
            return _error(404, "Request_ResourceNotFound")
        if len(parts) == 2:
            assert req.method == "GET"
            name = next(n for n, o in self.accounts.items() if o == oid)
            return httpx.Response(200, json={"id": oid, "userPrincipalName": name})
        if parts[2] == "calendars":
            assert req.method == "GET", f"a calendar was written to: {req.method} {req.url}"
            return self._calendars(req, oid, parts[3:])
        assert parts[2] == "events" and len(parts) == 4, req.url
        return self._event(req, oid, parts[3])

    def _calendars(self, req: httpx.Request, oid: str, rest: list[str]) -> httpx.Response:
        if not rest:
            if oid in self.unreadable:
                return _error(403, "ErrorAccessDenied")
            select = "id,name,owner,isDefaultCalendar,canEdit"
            assert req.url.params["$select"] == select and req.url.params["$top"] == "100"
            return httpx.Response(
                200, json={"value": [_selected(c, select) for c in self.calendars[oid].values()]}
            )
        assert rest[0] in self.calendars[oid] and rest[1:] == ["events"], req.url
        skip = int(req.url.params.get("$skip", "0"))
        if not skip:
            assert req.url.params["$select"] == LISTED_EVENT_PROPERTIES
            assert req.url.params["$top"] == "50"
        held = [e for e in self.events[oid].values() if e["_calendar"] == rest[0]]
        size = self.page or max(len(held), 1)
        body: dict[str, Any] = {
            "value": [_selected(e, LISTED_EVENT_PROPERTIES) for e in held[skip:skip + size]]
        }
        if skip + size < len(held):
            following = skip + size - (1 if self.overlap else 0)
            body["@odata.nextLink"] = f"{req.url.copy_with(query=None)}?$skip={following}"
        else:  # the calendar has been listed: what happens to it afterwards
            for vanished in self.vanishing & set(self.events[oid]):
                del self.events[oid][vanished]
            for invited in self.invited_later & set(self.events[oid]):
                self.events[oid][invited]["attendees"] = [CAROL]
        return httpx.Response(200, json=body)

    def _event(self, req: httpx.Request, oid: str, event_id: str) -> httpx.Response:
        event = self.events[oid].get(event_id)
        if event is None:
            return _error(404, "ErrorItemNotFound")
        if req.method == "DELETE":
            assert not event["attendees"], f"a meeting was deleted: {event_id}"
            assert not any(event["_exceptions"]), f"an invited occurrence was deleted: {event_id}"
            if event["type"] == "seriesMaster":
                assert event_id in self.expanded, f"its occurrences were not asked for: {event_id}"
            if event_id in self.refuse_deletes:
                return _error(403, "ErrorAccessDenied")
            del self.events[oid][event_id]
            self.deleted.append((oid, event_id))
            return httpx.Response(204)
        assert req.method == "GET", f"an event was written to: {req.method} {req.url}"
        answer: dict[str, Any] = {"id": event_id, "attendees": event["attendees"]}
        if "$expand" not in req.url.params:
            assert req.url.params["$select"] == "id,attendees"
            return httpx.Response(200, json=answer)
        # The one request Graph documents for the exceptions of a series.
        assert req.url.params["$select"] == "id,attendees,exceptionOccurrences"
        assert req.url.params["$expand"] == "exceptionOccurrences"
        assert event["type"] == "seriesMaster", f"not a series: {event_id}"
        if self.no_expand:
            return _error(400, "BadRequest")
        self.expanded.add(event_id)
        answer["exceptionOccurrences"] = [
            {"id": f"{event_id}~{n}", "attendees": people}
            for n, people in enumerate(event["_exceptions"])
        ]
        return httpx.Response(200, json=answer)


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


def _state(
    user: str, source_id: str, status: str, dest_id: str | None = None,
    workload: str = "calendar:primary",
) -> None:
    with session_scope() as session:
        upsert_item(session, user, workload, source_id, dest_id=dest_id, status=status)


def _rows(path: Path) -> list[dict[str, str]]:
    with open(path, newline="", encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh))


def _adam(tmp_path: Path) -> tuple[Config, _Tenant, str]:
    cfg = _setup(tmp_path, [("adam@src", ADAM)])
    tenant = _Tenant()
    return cfg, tenant, tenant.account(ADAM)


# ── what makes two events the same ────────────────────────────────────────── #


def _listed(event_id: str, **changes: Any) -> dict[str, Any]:
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.event(oid, event_id, **changes)
    return _selected(tenant.events[oid][event_id], LISTED_EVENT_PROPERTIES)


def test_subject_times_place_and_text_together_make_a_duplicate() -> None:
    first = _listed("E-1")
    assert dc.duplicate_groups([first, _listed("E-2")]) == [[first, _listed("E-2")]]
    # Spacing and case of what people typed do not tell two events apart.
    assert dc.duplicate_groups([first, _listed("E-2", subject=" budget  REVIEW ")])
    for different in (
        {"subject": "Budget preview"},
        {"start": "2026-11-03T15:30:00.0000000"},
        {"end": "2026-11-03T17:00:00.0000000"},
        {"all_day": True},
        {"location": "Room 5"},
        {"preview": "Numbers for the third quarter"},
        {"recurrence": WEEKLY},
    ):
        assert dc.duplicate_groups([first, _listed("E-2", **different)]) == [], different


def test_a_series_matches_a_series_with_the_same_recurrence() -> None:
    series = _listed("E-1", recurrence=WEEKLY)
    assert dc.duplicate_groups([series, _listed("E-2", recurrence=WEEKLY)])
    fortnightly = {**WEEKLY, "pattern": {**WEEKLY["pattern"], "interval": 2}}
    assert dc.duplicate_groups([series, _listed("E-2", recurrence=fortnightly)]) == []


def test_an_event_without_a_subject_is_never_matched() -> None:
    assert dc.duplicate_groups([_listed("E-1", subject=None), _listed("E-2", subject=None)]) == []
    assert dc.duplicate_groups([_listed("E-1", subject="  "), _listed("E-2", subject="")]) == []


def test_an_event_listed_twice_is_one_event() -> None:
    assert dc.duplicate_groups([_listed("E-1"), _listed("E-1")]) == []


def _copy(event_id: str, **changes: Any) -> dc.Copy:
    values: dict[str, Any] = {
        "id": event_id, "subject": "Budget review", "start": "2026-11-03T15:00:00.0000000",
        "end": "2026-11-03T16:00:00.0000000", "all_day": False, "recurring": False,
        "invitees": 0, "organizer": ADAM, "is_organizer": True,
        "created": "2026-12-01T10:00:00Z", "ical_uid": f"uid-{event_id}",
    }
    return dc.Copy(**{**values, **changes})


def _plan(*copies: dc.Copy) -> list[tuple[str, str, str]]:
    return [(copy.id, action, why) for copy, action, why in dc.settle(list(copies))]


def test_among_plain_copies_the_oldest_stays() -> None:
    assert _plan(
        _copy("E-late", created="2026-12-09T10:00:00Z"),
        _copy("E-early"),
        _copy("E-mid", created="2026-12-05T10:00:00Z"),
    ) == [("E-early", dc.KEEP, dc.IS_OLDEST), ("E-mid", dc.REMOVE, ""), ("E-late", dc.REMOVE, "")]


def test_a_copy_with_invitees_or_on_record_always_stays() -> None:
    plain = _copy("E-plain")  # the oldest, and still the one that goes
    late = "2026-12-09T10:00:00Z"
    assert _plan(plain, _copy("E-rec", created=late, recorded=True)) == [
        ("E-rec", dc.KEEP, dc.IS_RECORDED), ("E-plain", dc.REMOVE, ""),
    ]
    assert _plan(plain, _copy("E-meet", created=late, invitees=3)) == [
        ("E-meet", dc.KEEP, dc.HAS_INVITEES), ("E-plain", dc.REMOVE, ""),
    ]
    # Several that cannot go: all stay, and each says why.
    assert _plan(
        plain,
        _copy("E-rec", recorded=True),
        _copy("E-rec2", created=late, recorded=True),
        _copy("E-mine", invitees=2),
        _copy("E-theirs", invitees=2, is_organizer=False, organizer=BEA),
    ) == [
        ("E-rec", dc.KEEP, dc.IS_RECORDED),
        ("E-rec2", dc.KEPT_RECORDED, dc.STILL_ADDRESSED),
        ("E-mine", dc.KEPT_INVITEES, dc.ORGANISED_HERE),
        ("E-theirs", dc.KEPT_INVITEES, dc.INVITED_HERE),
        ("E-plain", dc.REMOVE, ""),
    ]


def test_the_state_database_names_the_events_it_has_a_copy_of(tmp_path: Path) -> None:
    _setup(tmp_path)
    _state("adam@src", "S-1", "done", "E-1")
    _state("adam@src", "S-2", "failed", "E-2", workload="calendar:team")  # an update failed
    _state("adam@src", "S-3", "failed")  # never created
    _state("adam@src", "S-4", "done", "M-1", workload="mail")
    _state("bea@src", "S-5", "done", "E-5")
    with session_scope() as session:
        assert recorded_event_ids(session, "adam@src") == {"E-1", "E-2"}


# ── a mailbox ─────────────────────────────────────────────────────────────── #


def _duplicated(tmp_path: Path) -> tuple[Config, _Tenant, str]:
    """Adam's calendars: one event three times in his own, a series twice, and
    a few things that only look like duplicates."""
    cfg, tenant, oid = _adam(tmp_path)
    tenant.event(oid, "E-first", created="2026-12-01T10:00:00Z")
    tenant.event(oid, "E-again", created="2026-12-09T10:00:00Z")
    tenant.event(oid, "E-third", created="2026-12-10T10:00:00Z")
    tenant.event(oid, "E-series", subject="Stand-up", recurrence=WEEKLY)
    tenant.event(oid, "E-series2", subject="Stand-up", recurrence=WEEKLY,
                 created="2026-12-09T10:00:00Z")
    tenant.event(oid, "E-other-day", start="2026-11-04T15:00:00.0000000",
                 end="2026-11-04T16:00:00.0000000")
    # The same event in a second calendar of his: as it should be.
    team = tenant.calendar(oid, "C-team", "Team")
    tenant.event(oid, "E-team", team)
    return cfg, tenant, oid


def test_duplicates_are_found_within_a_calendar_and_only_listed(tmp_path: Path) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    out = tmp_path / "dedupe_calendar_manifest.csv"
    result = dc.dedupe_calendars(cfg, _gc(tenant), detail=out)

    assert (result.mailboxes, result.calendars, result.events) == (1, 2, 7)
    assert (result.duplicated, result.extra) == (2, 3)
    assert result.outcomes == {dc.REMOVE: 3}
    assert result.by_user == {ADAM: (2, 3)}
    assert tenant.writes() == []
    assert [(r["action"], r["event_id"], r["calendar"], r["recurring"]) for r in _rows(out)] == [
        ("keep", "E-first", "Calendar", "no"),
        ("remove", "E-again", "Calendar", "no"),
        ("remove", "E-third", "Calendar", "no"),
        ("keep", "E-series", "Calendar", "yes"),
        ("remove", "E-series2", "Calendar", "yes"),
    ]
    first = _rows(out)[0]
    assert (first["why"], first["subject"], first["start"]) == (
        dc.IS_OLDEST, "Budget review", "2026-11-03T15:00:00.0000000"
    )
    assert (first["dest_user"], first["organizer"], first["is_organizer"]) == (ADAM, ADAM, "yes")
    assert (first["invitees"], first["recorded"], first["ical_uid"]) == ("0", "no", "uid-E-first")


def test_delete_removes_the_extra_copies(tmp_path: Path, caplog: pytest.LogCaptureFixture) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    out = tmp_path / "list.csv"
    with caplog.at_level("INFO"):
        result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True, detail=out)

    assert result.outcomes == {dc.REMOVED: 3}
    assert tenant.writes() == [
        f"DELETE /v1.0/users/{oid}/events/{event}" for event in ("E-again", "E-third", "E-series2")
    ]
    assert tenant.held(oid) == ["E-first", "E-other-day", "E-series"]
    assert tenant.held(oid, "C-team") == ["E-team"]
    assert [r["action"] for r in _rows(out)] == ["keep", "removed", "removed", "keep", "removed"]
    # Each delete is on record in the log, with what and where.
    assert f"Deleted a duplicate of 'Stand-up' (2026-11-03T15:00:00.0000000) from calendar " \
           f"'Calendar' of {ADAM}: E-series2" in caplog.text

    # Run again: there is nothing left to find.
    again = dc.dedupe_calendars(cfg, _gc(tenant), delete=True)
    assert (again.duplicated, again.extra) == (0, 0) and len(tenant.deleted) == 3


def test_a_copy_with_invitees_is_never_deleted(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    # A meeting an earlier run created with its invitees, twice, and the
    # invitation a colleague's copy of it sent: nothing here can go quietly.
    tenant.event(oid, "E-mine", attendees=(CAROL,))
    tenant.event(oid, "E-mine2", attendees=(CAROL,), created="2026-12-02T10:00:00Z")
    tenant.event(oid, "E-theirs", attendees=(CAROL,), organizer=BEA)
    # A meeting next to an appointment of the same event: the appointment goes.
    tenant.event(oid, "E-plain", subject="Review", created="2026-11-01T10:00:00Z")
    tenant.event(oid, "E-meeting", subject="Review", attendees=(CAROL,))
    out = tmp_path / "list.csv"

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True, detail=out)
    assert (result.duplicated, result.extra) == (2, 3)
    assert result.outcomes == {dc.KEPT_INVITEES: 2, dc.REMOVED: 1}
    assert tenant.deleted == [(oid, "E-plain")]
    assert {r["event_id"]: (r["action"], r["why"]) for r in _rows(out)} == {
        "E-mine": ("keep", dc.HAS_INVITEES),
        "E-mine2": (dc.KEPT_INVITEES, dc.ORGANISED_HERE),
        "E-theirs": (dc.KEPT_INVITEES, dc.INVITED_HERE),
        "E-meeting": ("keep", dc.HAS_INVITEES),
        "E-plain": ("removed", "deleted"),
    }
    theirs = next(r for r in _rows(out) if r["event_id"] == "E-theirs")
    assert (theirs["organizer"], theirs["is_organizer"], theirs["invitees"]) == (BEA, "no", "1")


def test_the_copy_on_record_is_never_deleted(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    # A second full pass after the state of the first was lost: the copy of
    # the second is the one the calendar job goes on updating.
    tenant.event(oid, "E-pass1", created="2026-12-01T10:00:00Z")
    tenant.event(oid, "E-pass2", created="2026-12-09T10:00:00Z")
    _state("adam@src", "S-1", "done", "E-pass2")
    # The source has this one twice itself, and both were migrated.
    tenant.event(oid, "E-twin1", subject="Lunch")
    tenant.event(oid, "E-twin2", subject="Lunch")
    _state("adam@src", "S-2", "done", "E-twin1")
    _state("adam@src", "S-3", "failed", "E-twin2")  # its last update failed: still the copy
    out = tmp_path / "list.csv"

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True, detail=out)
    assert result.outcomes == {dc.REMOVED: 1, dc.KEPT_RECORDED: 1}
    assert tenant.held(oid) == ["E-pass2", "E-twin1", "E-twin2"]
    assert {r["event_id"]: (r["action"], r["recorded"]) for r in _rows(out)} == {
        "E-pass2": ("keep", "yes"),
        "E-pass1": ("removed", "no"),
        "E-twin1": ("keep", "yes"),
        "E-twin2": (dc.KEPT_RECORDED, "yes"),
    }


def test_a_series_with_an_invited_occurrence_is_not_deleted(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    tenant.event(oid, "E-new", subject="Stand-up", recurrence=WEEKLY,
                 created="2026-12-09T10:00:00Z")
    # Nobody is on the series, but somebody was invited to one occurrence of
    # it: deleting the series would cancel that occurrence.
    tenant.event(oid, "E-old", subject="Stand-up", recurrence=WEEKLY, exceptions=((), (CAROL,)))
    _state("adam@src", "S-1", "done", "E-new")
    # A series whose changed occurrences have nobody on them goes.
    tenant.event(oid, "E-quiet", subject="Gym", recurrence=WEEKLY)
    tenant.event(oid, "E-quiet2", subject="Gym", recurrence=WEEKLY, exceptions=((),),
                 created="2026-12-09T10:00:00Z")
    out = tmp_path / "list.csv"

    listed = dc.dedupe_calendars(cfg, _gc(tenant), detail=out)
    # The list says the same as the run that deletes: it asks as well.
    assert listed.outcomes == {dc.KEPT_INVITEES: 1, dc.REMOVE: 1} and tenant.writes() == []
    assert {r["event_id"]: (r["action"], r["why"]) for r in _rows(out)}["E-old"] == (
        dc.KEPT_INVITEES, "1 changed occurrence(s) of the series have invitees"
    )

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True)
    assert result.outcomes == {dc.KEPT_INVITEES: 1, dc.REMOVED: 1}
    assert tenant.deleted == [(oid, "E-quiet2")]


def test_a_series_whose_occurrences_cannot_be_asked_for_is_not_deleted(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    tenant.event(oid, "E-1", recurrence=WEEKLY)
    tenant.event(oid, "E-2", recurrence=WEEKLY, created="2026-12-09T10:00:00Z")
    tenant.no_expand = True
    out = tmp_path / "list.csv"

    for delete, verb in ((False, "check"), (True, "delete")):
        result = dc.dedupe_calendars(cfg, _gc(tenant), delete=delete, detail=out)
        assert result.outcomes == {dc.FAILED: 1} and tenant.writes() == []
        assert f"Could not {verb} a copy of 'Budget review'" in caplog.text
    assert _rows(out)[1]["action"] == "failed" and "400" in _rows(out)[1]["why"]


def test_an_exception_that_comes_back_without_its_invitees_counts() -> None:
    def answer(req: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json={
            "id": "E-1", "attendees": [],
            "exceptionOccurrences": [{"id": "E-1~0", "attendees": []}, {"id": "E-1~1"}],
        })

    gc = GraphClient(token_provider=_Tokens())  # type: ignore[arg-type]
    gc._client = httpx.Client(transport=httpx.MockTransport(answer))
    from migrator.microsoft.calendar import event_invitees

    assert event_invitees(gc, "oid-adam", "E-1", series=True) == (0, 1)


def test_someone_else_s_calendar_and_a_read_only_one_are_not_read(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    shared = tenant.calendar(oid, "C-bea", "Bea", owner=BEA)
    holidays = tenant.calendar(oid, "C-holidays", "Holidays", can_edit=False)
    for calendar in (shared, holidays):
        tenant.event(oid, f"E-{calendar}-1", calendar)
        tenant.event(oid, f"E-{calendar}-2", calendar, created="2026-12-09T10:00:00Z")

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True)
    assert (result.calendars, result.calendars_skipped, result.events) == (1, 2, 0)
    assert not tenant.asked("C-bea") and not tenant.asked("C-holidays")
    assert tenant.writes() == []


def test_an_event_on_two_pages_of_a_listing_is_not_its_own_duplicate(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    for n in range(5):
        tenant.event(oid, f"E-{n}", subject=f"Event {n}")
    tenant.page, tenant.overlap = 2, True

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True)
    assert len(tenant.asked("C-main/events")) == 4  # paged, each page overlapping
    assert (result.events, result.duplicated) == (5, 0)
    assert tenant.writes() == []


def test_when_the_copy_that_was_to_stay_is_gone_the_next_one_stays(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    tenant.event(oid, "E-1", created="2026-12-01T10:00:00Z")
    tenant.event(oid, "E-2", created="2026-12-02T10:00:00Z")
    tenant.event(oid, "E-3", created="2026-12-03T10:00:00Z")
    tenant.event(oid, "E-a", subject="Lunch", created="2026-12-01T10:00:00Z")
    tenant.event(oid, "E-b", subject="Lunch", created="2026-12-02T10:00:00Z")
    tenant.vanishing = {"E-1", "E-a"}  # their owner deleted them once the calendar was listed
    out = tmp_path / "list.csv"

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True, detail=out)
    # Lunch is there once now: not a duplicate, and its last copy is not touched.
    assert (result.duplicated, result.extra) == (1, 1)
    assert tenant.deleted == [(oid, "E-3")] and tenant.held(oid) == ["E-2", "E-b"]
    assert [(r["event_id"], r["action"]) for r in _rows(out)] == [
        ("E-2", "keep"), ("E-3", "removed"),
    ]


def test_an_extra_copy_that_is_gone_or_has_been_invited_to_is_left(tmp_path: Path) -> None:
    cfg, tenant, oid = _adam(tmp_path)
    tenant.event(oid, "E-1", created="2026-12-01T10:00:00Z")
    tenant.event(oid, "E-gone", created="2026-12-02T10:00:00Z")
    tenant.event(oid, "E-invited", created="2026-12-03T10:00:00Z")
    tenant.vanishing, tenant.invited_later = {"E-gone"}, {"E-invited"}
    out = tmp_path / "list.csv"

    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True, detail=out)
    assert result.outcomes == {dc.GONE: 1, dc.KEPT_INVITEES: 1}
    assert tenant.writes() == [] and tenant.held(oid) == ["E-1", "E-invited"]
    assert {r["event_id"]: (r["action"], r["why"]) for r in _rows(out)} == {
        "E-1": ("keep", dc.IS_OLDEST),
        "E-gone": ("gone", "deleted since it was listed"),
        "E-invited": (dc.KEPT_INVITEES, "has invitees now"),
    }


def test_a_refused_delete_is_counted_and_the_run_goes_on(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    cfg, tenant, oid = _duplicated(tmp_path)
    tenant.refuse_deletes = {"E-again"}
    out = tmp_path / "list.csv"
    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True, detail=out)
    assert result.outcomes == {dc.FAILED: 1, dc.REMOVED: 2}
    assert tenant.deleted == [(oid, "E-third"), (oid, "E-series2")]
    assert [r["action"] for r in _rows(out) if r["event_id"] == "E-again"] == ["failed"]
    assert f"Could not delete a copy of 'Budget review' (2026-11-03T15:00:00.0000000) in " \
           f"calendar 'Calendar' of {ADAM}" in caplog.text


def test_a_mailbox_that_cannot_be_read_does_not_stop_the_others(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    adam, bea = tenant.account(ADAM), tenant.account(BEA)
    tenant.unreadable = {adam}
    tenant.event(bea, "E-1")
    tenant.event(bea, "E-2", created="2026-12-09T10:00:00Z")
    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True)
    assert (result.mailboxes, result.failed_accounts) == (1, 1)
    assert result.outcomes == {dc.REMOVED: 1}
    assert f"The calendars of {ADAM} could not be read to the end" in caplog.text


def test_an_account_two_mappings_migrate_into_is_read_once(tmp_path: Path) -> None:
    cfg = _setup(tmp_path, [("adam@src", ADAM), ("archive@src", ADAM)])
    tenant = _Tenant()
    oid = tenant.account(ADAM)
    tenant.event(oid, "E-1", created="2026-12-01T10:00:00Z")
    tenant.event(oid, "E-2", created="2026-12-02T10:00:00Z")
    _state("archive@src", "S-1", "done", "E-2")  # recorded under the second mapping
    result = dc.dedupe_calendars(cfg, _gc(tenant), delete=True)
    assert (result.mailboxes, result.outcomes[dc.REMOVED]) == (1, 1)
    assert len(tenant.asked("C-main/events")) == 1
    assert tenant.held(oid) == ["E-2"]


def test_only_the_users_asked_for_are_read(tmp_path: Path) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    tenant.account(ADAM)
    bea = tenant.account(BEA)
    result = dc.dedupe_calendars(
        cfg, _gc(tenant), [UserMapping(source_id="adam@src", dest_id=ADAM)]
    )
    assert result.mailboxes == 1 and not tenant.asked(bea) and not tenant.asked(BEA)


def test_an_account_the_state_database_knows_nothing_of_is_pointed_out(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    cfg = _setup(tmp_path)
    tenant = _Tenant()
    adam, bea = tenant.account(ADAM), tenant.account(BEA)
    for oid in (adam, bea):
        tenant.event(oid, "E-1", created="2026-12-01T10:00:00Z")
        tenant.event(oid, "E-2", created="2026-12-02T10:00:00Z")
    _state("bea@src", "S-9", "done", "E-other")  # bea's calendar was migrated from here
    dc.dedupe_calendars(cfg, _gc(tenant))
    assert f"{ADAM}: the state database has no event of this account on record" in caplog.text
    assert f"{BEA}: the state database" not in caplog.text


# ── the command ───────────────────────────────────────────────────────────── #


def _command(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, tenant: _Tenant, *args: str
) -> tuple[int, str]:
    """`dedupe-calendar` for adam and bea; exit code and output."""
    real_client = httpx.Client
    monkeypatch.setattr(
        graph_client.httpx, "Client",
        lambda **_kw: real_client(transport=httpx.MockTransport(tenant)),
    )
    monkeypatch.setattr(MSTokenProvider, "from_config", classmethod(lambda cls, cfg: _Tokens()))
    monkeypatch.setattr("migrator.cli._setup_logging", lambda level, log_file: None)
    config = tmp_path / "config.yaml"
    config.write_text(yaml.safe_dump(_config_dict(tmp_path, USERS)), encoding="utf-8")
    result = CliRunner().invoke(
        app, ["dedupe-calendar", "--config", str(config), *args], env={"COLUMNS": "400"}
    )
    return result.exit_code, " ".join(result.output.split())


def test_command_lists_then_deletes(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    _setup(tmp_path)
    tenant = _Tenant()
    adam, bea = tenant.account(ADAM), tenant.account(BEA)
    for n in (1, 2, 3):
        tenant.event(adam, f"E-a{n}", created=f"2026-12-0{n}T10:00:00Z")
    tenant.event(bea, "E-b1", created="2026-12-01T10:00:00Z")
    tenant.event(bea, "E-b2", created="2026-12-02T10:00:00Z")
    tenant.event(bea, "E-m1", subject="Review", attendees=(CAROL,))
    tenant.event(bea, "E-m2", subject="Review", attendees=(CAROL,))
    tenant.calendar(bea, "C-adam", "Adam", owner=ADAM)
    out = tmp_path / "dedupe_calendar_manifest.csv"

    code, text = _command(tmp_path, monkeypatch, tenant, "--output", str(out))
    assert code == 0
    assert "Read 2 mailbox(es), 2 calendar(s), 7 event(s): 3 event(s) are in the same " \
           "calendar more than once, as 4 extra copy(ies)." in text
    assert f"{ADAM}: 2 extra copy(ies) of 1 event(s)" in text
    assert "3 can be deleted: no invitees, and not a copy the migration recorded" in text
    assert "1 kept: they have invitees, and deleting a meeting sends" in text
    assert "Nothing was changed. Run the command again with --delete" in text
    assert "1 calendar(s) that belong to someone else or cannot be written to were not read" in text
    assert tenant.writes() == [] and len(_rows(out)) == 7

    code, text = _command(tmp_path, monkeypatch, tenant, "--output", str(out), "--delete")
    assert code == 0 and "3 deleted" in text and "Nothing was changed" not in text
    assert tenant.held(adam) == ["E-a1"]
    assert tenant.held(bea) == ["E-b1", "E-m1", "E-m2"]

    code, text = _command(
        tmp_path, monkeypatch, tenant, "--output", str(out), "--delete", "--user", "adam@src"
    )
    assert code == 0
    assert "Read 1 mailbox(es), 1 calendar(s), 1 event(s): no event is in the same calendar " \
           "twice." in text


def test_command_exits_1_when_something_was_left(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _setup(tmp_path)
    tenant = _Tenant()
    adam = tenant.account(ADAM)
    tenant.event(adam, "E-1", created="2026-12-01T10:00:00Z")
    tenant.event(adam, "E-2", created="2026-12-02T10:00:00Z")
    tenant.refuse_deletes = {"E-2"}
    out = str(tmp_path / "list.csv")

    # bea's account does not exist in the tenant: reported, adam's is still read.
    code, text = _command(tmp_path, monkeypatch, tenant, "--output", out)
    assert code == 1 and "1 mailbox(es) were not found or their calendars could not be" in text
    assert "1 extra copy(ies)" in text

    code, text = _command(tmp_path, monkeypatch, tenant, "--output", out, "--delete")
    assert code == 1 and "1 could not be checked or deleted" in text and "Traceback" not in text

    code, text = _command(tmp_path, monkeypatch, tenant, "--output", out, "--user", "nobody@src")
    assert code == 1 and tenant.deleted == []
