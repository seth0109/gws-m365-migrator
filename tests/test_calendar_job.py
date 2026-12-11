"""End-to-end calendar_job main loop against a fake source + fake Graph client.

Delta passes must PATCH already-migrated events that changed at the source and
delete ones that were cancelled, instead of skipping every `done` item.

By default nobody is invited (`workloads.calendar.invitations: none`): events
are written without attendees, a Teams meeting is marked and lists its
participants, a copy an earlier run created with invitees is neither changed
nor deleted, and a calendar that belongs to someone else is not migrated.
"""
from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path
from typing import Any

import pytest
from sqlalchemy import select

import migrator
from migrator.config import Config, UserMapping
from migrator.connectors.base import BaseSource, CalendarRef, SourceEvent
from migrator.context import JobContext
from migrator.state.db import get_cursor, init_db, save_cursor, session_scope, upsert_item
from migrator.state.models import ItemMap
from migrator.whatif import ManifestWriter
from migrator.workloads.calendar_job import run_calendar

_USER = UserMapping(source_id="a@old.com", dest_id="a@new.com")
_CFG = Config.model_validate({
    "source": {"type": "imap", "host": "h"},
    "destination": {"tenant_id": "t", "client_id": "c", "client_secret": "s"},
    "users": [{"source_id": "a@old.com", "dest_id": "a@new.com"}],
})
_KEY = "calendar:cal-1"


class _Src(BaseSource):
    capabilities = {"calendar"}

    def __init__(self, events: list[SourceEvent]) -> None:
        super().__init__()
        self.events = events

    def list_calendars(self, user: UserMapping) -> list[CalendarRef]:
        return [CalendarRef(cal_id="cal-1", name="Work")]

    def iter_events(
        self, user: UserMapping, cal: CalendarRef, since: str | None
    ) -> Iterator[SourceEvent]:
        self._set_cursor(_KEY, "sync-2")
        yield from self.events


class _GC:
    def __init__(self, fail_patch: bool = False, meetings: tuple[str, ...] = ()) -> None:
        self.posts: list[tuple[str, dict[str, Any]]] = []
        self.patches: list[tuple[str, dict[str, Any]]] = []
        self.deletes: list[str] = []
        self.gets: list[str] = []
        self.fail_patch = fail_patch
        # Destination event ids that have invitees: copies an earlier run made.
        self.meetings = meetings

    def get(self, path: str, **kw: Any) -> dict[str, Any]:
        self.gets.append(path)
        if path.endswith("/calendars"):
            return {"value": [{"id": "mscal", "name": "Work"}]}
        if "/events/" in path:
            assert kw["params"] == {"$select": "id,attendees"}
            event_id = path.rsplit("/", 1)[1]
            invited = [{"emailAddress": {"address": "pat@partner.example"}}]
            return {"id": event_id, "attendees": invited if event_id in self.meetings else []}
        return {"id": "ms-uid"}

    def post(self, path: str, **kw: Any) -> dict[str, Any]:
        self.posts.append((path, kw["json"]))
        return {"id": f"dest-{len(self.posts)}"}

    def patch(self, path: str, **kw: Any) -> None:
        if self.fail_patch:
            raise RuntimeError("patch boom")
        self.patches.append((path, kw["json"]))

    def delete(self, path: str, **kw: Any) -> None:
        self.deletes.append(path)


def _event(eid: str, subject: str, h: str, cancelled: bool = False) -> SourceEvent:
    return SourceEvent(
        source_id=eid, graph_body={} if cancelled else {"subject": subject},
        is_cancelled=cancelled, source_hash=h,
    )


def _run(events: list[SourceEvent], gc: _GC, mode: str = "full") -> None:
    run_calendar(JobContext(_USER, _Src(events), gc, mode, _CFG))  # type: ignore[arg-type]


def _seed_delta_cursor() -> None:
    with session_scope() as s:
        save_cursor(s, "a@old.com", _KEY, "sync-1")


def _row(eid: str) -> tuple[str, str | None, str | None]:
    with session_scope() as s:
        return s.execute(
            select(ItemMap.status, ItemMap.dest_id, ItemMap.source_hash)
            .where(ItemMap.source_id == eid)
        ).one()


def test_full_pass_creates_in_calendar_and_records_hash(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    gc = _GC()
    _run([_event("e1", "Standup", "h1")], gc)
    assert gc.posts == [("/users/ms-uid/calendars/mscal/events", {"subject": "Standup"})]
    assert _row("e1") == ("done", "dest-1", "h1")
    with session_scope() as s:
        assert get_cursor(s, "a@old.com", _KEY) == "sync-2"


def test_delta_syncs_seeded_calendars_then_fails_for_one_without_a_cursor(tmp_path: Path) -> None:
    import pytest

    from migrator.workloads.cursors import NoDeltaCursor

    class _TwoCalendars(_Src):
        def list_calendars(self, user: UserMapping) -> list[CalendarRef]:
            # "Side project" was created at the source after the full pass.
            return [CalendarRef("cal-new", "Side project"), CalendarRef("cal-1", "Work")]

        def iter_events(
            self, user: UserMapping, cal: CalendarRef, since: str | None
        ) -> Iterator[SourceEvent]:
            assert cal.cal_id == "cal-1", "an unseeded calendar must not be read in a delta"
            yield from super().iter_events(user, cal, since)

    init_db(tmp_path / "s.db")
    _seed_delta_cursor()
    gc = _GC()
    src = _TwoCalendars([_event("e1", "Standup", "h1")])
    with pytest.raises(NoDeltaCursor, match="'Side project'.*migrator calendar --user a@old.com"):
        run_calendar(JobContext(_USER, src, gc, "delta", _CFG))  # type: ignore[arg-type]
    # The seeded calendar was still synced and its cursor advanced; nothing was
    # created for the new one (a full `calendar` run migrates it).
    assert gc.posts == [("/users/ms-uid/calendars/mscal/events", {"subject": "Standup"})]
    with session_scope() as s:
        assert get_cursor(s, "a@old.com", _KEY) == "sync-2"
        assert get_cursor(s, "a@old.com", "calendar:cal-new") is None


def test_full_rerun_skips_done(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _run([_event("e1", "Standup", "h1")], _GC())
    gc = _GC()
    _run([_event("e1", "Standup moved", "h2")], gc)
    assert gc.posts == [] and gc.patches == []


def test_delta_changed_event_is_patched(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _run([_event("e1", "Standup", "h1")], _GC())
    _seed_delta_cursor()
    gc = _GC()
    _run([_event("e1", "Standup moved", "h2")], gc, mode="delta")
    assert gc.posts == []
    assert gc.patches == [("/users/ms-uid/events/dest-1", {"subject": "Standup moved"})]
    assert _row("e1") == ("done", "dest-1", "h2")


def test_delta_unchanged_event_makes_no_graph_call(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _run([_event("e1", "Standup", "h1")], _GC())
    _seed_delta_cursor()
    gc = _GC()
    _run([_event("e1", "Standup", "h1")], gc, mode="delta")
    assert gc.posts == [] and gc.patches == []


def test_cancelled_done_event_is_deleted_in_any_mode(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _run([_event("e1", "Standup", "h1")], _GC())
    gc = _GC()
    _run([_event("e1", "", "h2", cancelled=True)], gc)  # full re-run, showDeleted=True
    assert gc.deletes == ["/users/ms-uid/events/dest-1"]
    assert _row("e1")[0] == "skipped"


def test_failed_update_keeps_dest_id_then_patches_on_retry(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _run([_event("e1", "Standup", "h1")], _GC())
    _seed_delta_cursor()
    _run([_event("e1", "Moved", "h2")], _GC(fail_patch=True), mode="delta")
    assert _row("e1") == ("failed", "dest-1", "h1")
    with session_scope() as s:
        assert get_cursor(s, "a@old.com", _KEY) == "sync-1"  # held back

    gc = _GC()
    _run([_event("e1", "Moved", "h2")], gc, mode="delta")
    assert gc.posts == [] and len(gc.patches) == 1  # no duplicate event
    assert _row("e1") == ("done", "dest-1", "h2")


# ── nobody is invited ─────────────────────────────────────────────────────────

_JOIN = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0"
_INVITING = Config.model_validate(
    _CFG.model_dump(mode="json") | {"workloads": {"calendar": {"invitations": "all"}}}
)


def _meeting(eid: str, h: str = "h1", description: str = "Agenda", **kw: Any) -> SourceEvent:
    """A meeting Bob organised: Alice (the mailbox owner here), Bob and Pat are on it."""
    people = [("a@old.com", "Alice"), ("bob@old.com", "Bob"), ("pat@partner.example", "Pat")]
    return SourceEvent(
        source_id=eid,
        graph_body={
            "subject": "Design review",
            "body": {"contentType": "text", "content": description},
            "attendees": [
                {"emailAddress": {"address": address, "name": name}, "type": "required"}
                for address, name in people
            ],
        },
        source_hash=h,
        organizer={"name": "Bob", "address": "bob@old.com"},
        **kw,
    )


def test_an_event_is_created_without_its_invitees(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    gc = _GC()
    _run([_meeting("m1")], gc)
    assert gc.posts == [(
        "/users/ms-uid/calendars/mscal/events",
        {"subject": "Design review", "body": {"contentType": "text", "content": "Agenda"}},
    )]
    assert _row("m1") == ("done", "dest-1", "h1")


def test_with_invitations_all_an_event_is_created_with_its_attendees(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    gc = _GC()
    run_calendar(JobContext(_USER, _Src([_meeting("m1")]), gc, "full", _INVITING))  # type: ignore[arg-type]
    ((_, body),) = gc.posts
    # As before: everybody on it, the migrated account at its new address.
    assert [a["emailAddress"]["address"] for a in body["attendees"]] == [
        "a@new.com", "bob@old.com", "pat@partner.example",
    ]
    assert body["subject"] == "Design review"


def test_a_teams_meeting_is_marked_and_lists_its_participants(tmp_path: Path) -> None:
    cfg = Config.model_validate(_CFG.model_dump(mode="json") | {"users": [
        {"source_id": "a@old.com", "dest_id": "a@new.com"},
        {"source_id": "bob@old.com", "dest_id": "bob@new.com"},
    ]})
    init_db(tmp_path / "s.db")
    gc = _GC()
    events = [_meeting("m1", description=f"Join: {_JOIN}"), _meeting("m2")]
    run_calendar(JobContext(_USER, _Src(events), gc, "full", cfg))  # type: ignore[arg-type]

    teams, plain = (body for _, body in gc.posts)
    assert teams["subject"] == "[TEAMS] Design review" and "attendees" not in teams
    # The organizer first; migrated accounts at the addresses they have now.
    assert teams["body"]["content"] == (
        f"Join: {_JOIN}\n\n----------\n"
        "Participants of the original meeting (migrated without invitees):\n"
        "- Bob <bob@new.com> (organizer)\n"
        "- Alice <a@new.com>\n"
        "- Pat <pat@partner.example>"
    )
    # Any other meeting is an appointment like the rest.
    assert plain == {
        "subject": "Design review", "body": {"contentType": "text", "content": "Agenda"},
    }


def test_a_link_kept_beside_the_event_marks_it_too(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    gc = _GC()
    _run([_meeting("m1", online_meeting_url=_JOIN)], gc)
    ((_, body),) = gc.posts
    assert body["subject"] == "[TEAMS] Design review"
    assert f"Microsoft Teams meeting: {_JOIN}" in body["body"]["content"]


def test_a_delta_updates_an_appointment_in_place_without_invitees(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _run([_meeting("m1")], _GC())
    _seed_delta_cursor()
    gc = _GC()
    _run([_meeting("m1", "h2", description=f"Now on Teams: {_JOIN}")], gc, mode="delta")
    ((path, body),) = gc.patches
    assert path == "/users/ms-uid/events/dest-1" and gc.posts == []
    assert body["subject"] == "[TEAMS] Design review" and "attendees" not in body
    assert gc.gets.count("/users/ms-uid/events/dest-1") == 1  # asked whether it has invitees
    assert _row("m1") == ("done", "dest-1", "h2")


def test_a_copy_an_earlier_run_created_with_invitees_is_not_updated(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    """Changing a meeting as its organizer makes Exchange notify the invitees."""
    init_db(tmp_path / "s.db")
    _seed_delta_cursor()
    with session_scope() as s:
        upsert_item(s, "a@old.com", _KEY, "m1", dest_id="old-1", status="done", source_hash="h1")
        upsert_item(s, "a@old.com", _KEY, "m2", dest_id="old-2", status="done", source_hash="h1")
    gc = _GC(meetings=("old-1",))

    with caplog.at_level("INFO"):
        _run([_meeting("m1", "h2"), _meeting("m2", "h2")], gc, mode="delta")

    # old-2 has no invitees (an appointment already): it is brought up to date.
    assert [path for path, _ in gc.patches] == ["/users/ms-uid/events/old-2"]
    assert gc.posts == [] and gc.deletes == []
    # The meeting copy and its row are as they were, and that is not a failure.
    assert _row("m1") == ("done", "old-1", "h1") and _row("m2") == ("done", "old-2", "h2")
    with session_scope() as s:
        assert get_cursor(s, "a@old.com", _KEY) == "sync-2"
    assert "Event m1 was migrated with invitees by an earlier run: not updated" in caplog.text
    assert "1 event(s) of a@old.com were left as an earlier run created them" in caplog.text


def test_a_copy_with_invitees_is_not_deleted_when_the_source_event_is_cancelled(
    tmp_path: Path,
) -> None:
    """Deleting a meeting as its organizer sends every invitee a cancellation."""
    init_db(tmp_path / "s.db")
    with session_scope() as s:
        upsert_item(s, "a@old.com", _KEY, "m1", dest_id="old-1", status="done", source_hash="h1")
        upsert_item(s, "a@old.com", _KEY, "m2", dest_id="old-2", status="done", source_hash="h1")
    gc = _GC(meetings=("old-1",))
    _run([_event("m1", "", "h2", cancelled=True), _event("m2", "", "h2", cancelled=True)], gc)
    assert gc.deletes == ["/users/ms-uid/events/old-2"]
    assert _row("m1")[:2] == ("done", "old-1") and _row("m2")[0] == "skipped"


def test_with_invitations_all_earlier_copies_are_changed_as_before(tmp_path: Path) -> None:
    init_db(tmp_path / "s.db")
    _seed_delta_cursor()
    with session_scope() as s:
        upsert_item(s, "a@old.com", _KEY, "m1", dest_id="old-1", status="done", source_hash="h1")
        upsert_item(s, "a@old.com", _KEY, "m2", dest_id="old-2", status="done", source_hash="h1")
    gc = _GC(meetings=("old-1", "old-2"))
    events = [_meeting("m1", "h2"), _event("m2", "", "h2", cancelled=True)]
    run_calendar(JobContext(_USER, _Src(events), gc, "delta", _INVITING))  # type: ignore[arg-type]
    assert [path for path, _ in gc.patches] == ["/users/ms-uid/events/old-1"]
    assert "attendees" in gc.patches[0][1]
    assert gc.deletes == ["/users/ms-uid/events/old-2"]
    assert not [path for path in gc.gets if "/events/" in path]  # nothing to find out


class _WithBobs(_Src):
    """Alice's own calendar, and one Bob shared with her."""

    def list_calendars(self, user: UserMapping) -> list[CalendarRef]:
        return [CalendarRef("bobs", "Bob", shared=True), CalendarRef("cal-1", "Work", primary=True)]

    def iter_events(
        self, user: UserMapping, cal: CalendarRef, since: str | None
    ) -> Iterator[SourceEvent]:
        assert cal.cal_id == "cal-1", "someone else's calendar must not be read"
        yield from super().iter_events(user, cal, since)


@pytest.mark.parametrize("config", [_CFG, _INVITING], ids=["none", "all"])
def test_a_calendar_that_belongs_to_someone_else_is_not_migrated(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, config: Config
) -> None:
    init_db(tmp_path / "s.db")
    gc = _GC()
    src = _WithBobs([_event("e1", "Standup", "h1")])
    with caplog.at_level("INFO"):
        run_calendar(JobContext(_USER, src, gc, "full", config))  # type: ignore[arg-type]
    assert gc.posts == [("/users/ms-uid/calendars/mscal/events", {"subject": "Standup"})]
    assert "Calendar 'Bob' on a@old.com's list belongs to someone else: not migrated" in caplog.text

    # A delta does not ask for a cursor it will never have.
    gc = _GC()
    run_calendar(JobContext(_USER, src, gc, "delta", config))  # type: ignore[arg-type]
    assert gc.posts == [] and gc.patches == []


def test_whatif_says_what_becomes_of_the_invitees(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import csv

    events = [
        _event("e1", "Dentist", "h1"),
        _meeting("m1", notes="recurring"),
        _meeting("m2", description=f"Join: {_JOIN}"),
        _event("gone", "", "h1", cancelled=True),
    ]

    def notes(config: Config) -> dict[str, str]:
        out = tmp_path / "whatif_manifest.csv"
        with ManifestWriter(out) as manifest:
            monkeypatch.setattr(migrator, "_current_manifest", manifest)
            run_calendar(JobContext(_USER, _WithBobs(events), None, "whatif", config))
        with out.open(encoding="utf-8", newline="") as fh:
            return {row["source_id"]: row["notes"] for row in csv.DictReader(fh)}

    assert notes(_CFG) == {
        "e1": "",
        "m1": "recurring; 3 invitee(s) left off",
        "m2": "marked [TEAMS], 3 participant(s) listed, nobody invited",
        "gone": "cancelled",
    }
    assert notes(_INVITING) == {"e1": "", "m1": "recurring", "m2": "", "gone": "cancelled"}
