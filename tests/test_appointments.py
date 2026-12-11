"""Events migrated without invitees (`workloads.calendar.invitations: none`).

Graph mails an invitation to every attendee of an event created with
attendees, and that cannot be turned off, so by default the calendar job
creates every event as an appointment. What these tests pin: the conversion
itself (invitees and meeting-only properties off, nothing else touched, the
body handed in not changed); how a Microsoft Teams meeting is recognised, and
that it alone gets the `[TEAMS] ` prefix and the list of its participants;
what the connectors say about an event's organizer and conference link; which
Google calendars belong to someone else; and the config switch.
"""
from __future__ import annotations

import copy
from pathlib import Path
from typing import Any

import pytest
from pydantic import ValidationError

from migrator.config import (
    Config,
    GoogleWorkspaceSourceConfig,
    Microsoft365SourceConfig,
    UserMapping,
)
from migrator.connectors import google as google_connector
from migrator.connectors.base import CalendarRef
from migrator.connectors.google import GoogleWorkspaceSource
from migrator.connectors.m365 import M365Source
from migrator.transform.appointments import TEAMS_PREFIX, as_appointment, teams_link, treatment

JOIN = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%7d"
ALICE = UserMapping(source_id="alice@old.example", dest_id="alice@new.example")


def _attendee(address: str, name: str | None = None, kind: str = "required") -> dict[str, Any]:
    return {"emailAddress": {"address": address, "name": name or address}, "type": kind}


def _meeting(description: str = "", content_type: str = "text", **extra: Any) -> dict[str, Any]:
    return {
        "subject": "Design review",
        "body": {"contentType": content_type, "content": description},
        "start": {"dateTime": "2027-01-12T15:00:00", "timeZone": "UTC"},
        "end": {"dateTime": "2027-01-12T16:00:00", "timeZone": "UTC"},
        "attendees": [
            _attendee("alice@new.example", "Alice"),
            _attendee("bob@new.example", "Bob"),
            _attendee("pat@partner.example", kind="optional"),
        ],
        **extra,
    }


# ── which events are Teams meetings ───────────────────────────────────────────


@pytest.mark.parametrize(
    "text",
    [
        JOIN,
        f"Join here: {JOIN} (opens Teams)",
        "https://teams.microsoft.com/meet/2233445566778?p=AbCdEf",  # the short form
        "https://teams.live.com/meet/9876543210123",  # a personal account's
        "https://gov.teams.microsoft.us/l/meetup-join/19%3ameeting_x%40thread.v2/0",  # GCC High
        "https://dod.teams.microsoft.us/l/meetup-join/19%3ameeting_x%40thread.v2/0",
        "HTTPS://TEAMS.MICROSOFT.COM/L/MEETUP-JOIN/19%3AMEETING_X/0",
        # Wrapped by a mail filter: the link is percent-encoded inside another.
        "https://nam02.safelinks.protection.outlook.com/?url=https%3A%2F%2Fteams.microsoft.com"
        "%2Fl%2Fmeetup-join%2F19%253ameeting_x%2F0&data=05",
    ],
)
def test_a_teams_join_link_is_recognised(text: str) -> None:
    assert teams_link(text) is not None


@pytest.mark.parametrize(
    "text",
    [
        "",
        None,
        "https://meet.google.com/abc-defg-hij",  # other conferences are not looked at
        "https://zoom.us/j/1234567890",
        "https://teams.microsoft.com/",  # the app, not a meeting
        "https://www.microsoft.com/microsoft-teams/join-a-meeting",
        "Let's talk about teams.microsoft.com/l/meetup-join next week",  # no link
        "https://teams.microsoft.com.evil.example/l/meetup-join/19%3ameeting_x",
    ],
)
def test_anything_else_is_not_a_teams_meeting(text: Any) -> None:
    assert teams_link(text) is None


def test_the_link_is_read_out_of_html_and_the_first_one_wins() -> None:
    html = f'<p>Agenda</p><a href="{JOIN}&amp;x=1">Join</a> or <a href="{JOIN}">here</a>'
    assert teams_link(None, "", html, "https://teams.live.com/meet/1") == f"{JOIN}&x=1"


# ── the conversion ────────────────────────────────────────────────────────────


def test_an_event_loses_its_invitees_and_nothing_else() -> None:
    body = _meeting(
        "Agenda: https://meet.google.com/abc-defg-hij",
        location={"displayName": "Room 4"},
        recurrence={"pattern": {"type": "weekly"}, "range": {"type": "noEnd"}},
        isAllDay=False,
    )
    before = copy.deepcopy(body)

    out = as_appointment(body, organizer={"name": "Alice", "address": "alice@new.example"})

    assert "attendees" not in out
    assert out == {key: value for key, value in before.items() if key != "attendees"}
    assert body == before  # the body handed in is not changed


def test_what_only_means_something_on_a_meeting_is_taken_off() -> None:
    body = _meeting(
        responseRequested=True, allowNewTimeProposals=True, isOnlineMeeting=True,
        onlineMeetingProvider="teamsForBusiness", onlineMeeting={"joinUrl": "https://x.example"},
        onlineMeetingUrl="https://x.example", organizer={"emailAddress": {"address": "a@b.c"}},
        importance="high", showAs="busy", isReminderOn=True,
    )
    out = as_appointment(body)
    assert sorted(out) == [
        "body", "end", "importance", "isReminderOn", "showAs", "start", "subject",
    ]


def test_a_teams_meeting_gets_the_prefix_and_its_participants_in_a_text_body() -> None:
    body = _meeting(f"Agenda attached.\nJoin: {JOIN}\n")
    out = as_appointment(body, organizer={"name": "Bob", "address": "bob@new.example"})

    assert out["subject"] == "[TEAMS] Design review"
    assert "attendees" not in out
    assert out["body"] == {
        "contentType": "text",
        "content": (
            f"Agenda attached.\nJoin: {JOIN}\n\n----------\n"
            "Participants of the original meeting (migrated without invitees):\n"
            "- Bob <bob@new.example> (organizer)\n"
            "- Alice <alice@new.example>\n"
            "- pat@partner.example (optional)"
        ),
    }
    assert body["subject"] == "Design review" and JOIN in body["body"]["content"]


def test_in_an_html_body_the_participants_are_a_list_and_names_are_text() -> None:
    body = _meeting(f'<p>Agenda</p><a href="{JOIN}">Join</a>', content_type="html")
    body["attendees"] = [_attendee("eve@partner.example", "<b>Eve</b> & co")]
    out = as_appointment(body, organizer={"name": "Bob", "address": "bob@new.example"})
    assert out["body"]["contentType"] == "html"
    assert out["body"]["content"] == (
        f'<p>Agenda</p><a href="{JOIN}">Join</a><hr>'
        "<p>Participants of the original meeting (migrated without invitees):</p>"
        "<ul><li>Bob &lt;bob@new.example&gt; (organizer)</li>"
        "<li>&lt;b&gt;Eve&lt;/b&gt; &amp; co &lt;eve@partner.example&gt;</li></ul>"
    )


def test_the_organizer_is_listed_first_and_nobody_twice() -> None:
    body = _meeting(JOIN)
    body["attendees"] += [_attendee("BOB@new.example", "Bob"), {"type": "required"}, "junk"]
    out = as_appointment(body, organizer={"name": "Bob", "address": "bob@new.example"})
    assert out["body"]["content"].splitlines()[-3:] == [
        "- Bob <bob@new.example> (organizer)",
        "- Alice <alice@new.example>",
        "- pat@partner.example (optional)",
    ]


def test_the_link_can_be_in_the_location() -> None:
    body = _meeting("Agenda", location={"displayName": f"Teams: {JOIN}"})
    out = as_appointment(body)
    assert out["subject"].startswith(TEAMS_PREFIX)
    assert out["location"] == body["location"]
    assert out["body"]["content"].startswith("Agenda\n\n----------\nParticipants of the")


def test_a_link_that_is_only_on_the_conference_is_put_in_the_body() -> None:
    # An add-on keeps its join link beside the event, not in its description.
    text = as_appointment(_meeting("Agenda"), online_meeting_url=JOIN)
    assert text["subject"] == "[TEAMS] Design review"
    assert text["body"]["content"].startswith(
        f"Agenda\n\n----------\nMicrosoft Teams meeting: {JOIN}\n\nParticipants of the"
    )
    html = as_appointment(_meeting("<p>Agenda</p>", "html"), online_meeting_url=JOIN)
    assert f'<hr><p>Microsoft Teams meeting: <a href="{JOIN}">{JOIN}</a></p><p>Part' in (
        html["body"]["content"]
    )
    # With nothing in the description the block is all there is.
    empty = _meeting("")
    del empty["attendees"], empty["body"]
    assert as_appointment(empty, online_meeting_url=JOIN)["body"] == {
        "contentType": "text", "content": f"Microsoft Teams meeting: {JOIN}",
    }
    # A link the event already shows is not repeated.
    shown = as_appointment(_meeting(f"Join {JOIN}"), online_meeting_url=JOIN)
    assert shown["body"]["content"].count(JOIN) == 1


def test_another_providers_conference_is_not_marked() -> None:
    out = as_appointment(_meeting("Agenda"), online_meeting_url="https://meet.google.com/abc")
    assert out["subject"] == "Design review" and out["body"]["content"] == "Agenda"


def test_the_prefix_is_put_on_once() -> None:
    body = _meeting(JOIN, subject="[teams] Design review")
    assert as_appointment(body)["subject"] == "[teams] Design review"
    again = as_appointment(as_appointment(_meeting(JOIN)))
    assert again["subject"] == "[TEAMS] Design review"


def test_a_teams_meeting_with_nobody_on_it_is_only_marked() -> None:
    body = _meeting(f"Join {JOIN}")
    del body["attendees"]
    out = as_appointment(body)
    assert out["subject"] == "[TEAMS] Design review" and out["body"] == body["body"]


def test_the_whatif_note_says_what_becomes_of_the_invitees() -> None:
    assert treatment({"subject": "Dentist"}) == ""
    assert treatment(_meeting("Agenda")) == "3 invitee(s) left off"
    assert treatment(_meeting(JOIN)) == (
        "marked [TEAMS], 3 participant(s) listed, nobody invited"
    )
    assert treatment({"subject": "x"}, JOIN) == (
        "marked [TEAMS], 0 participant(s) listed, nobody invited"
    )


# ── the switch ────────────────────────────────────────────────────────────────


def _config(**calendar: Any) -> Config:
    return Config.model_validate({
        "source": {"type": "imap", "host": "h"},
        "destination": {"tenant_id": "t", "client_id": "c", "client_secret": "s"},
        "users": [ALICE.model_dump()],
        "workloads": {"calendar": calendar},
    })


def test_nobody_is_invited_unless_the_config_asks_for_it() -> None:
    assert _config().workloads.calendar.invitations == "none"
    assert _config(invitations="all", concurrency=2).workloads.calendar.invitations == "all"
    with pytest.raises(ValidationError, match="invitations"):
        _config(invitations="organizer")


# ── what the sources say about an event ───────────────────────────────────────


def _google(monkeypatch: pytest.MonkeyPatch, calendars: list[dict[str, Any]],
            events: list[dict[str, Any]]) -> GoogleWorkspaceSource:
    monkeypatch.setattr(google_connector, "list_calendars", lambda cfg, email: calendars)
    monkeypatch.setattr(
        google_connector, "iter_events", lambda cfg, email, cal_id, since: (events, "tok")
    )
    return GoogleWorkspaceSource(
        GoogleWorkspaceSourceConfig(service_account_key_file=Path("k.json"), admin_email="a@x"),
        "categories",
    )


def test_google_calendars_of_other_people_are_told_from_the_users_own(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    group = "@group.calendar.google.com"
    calendars = [
        {"id": "alice@old.example", "summary": "Alice", "primary": True, "accessRole": "owner"},
        # A colleague's own calendar, however much access she was given to it.
        {"id": "bob@old.example", "summary": "Bob", "accessRole": "reader"},
        {"id": "carol@old.example", "summary": "Carol", "accessRole": "owner"},
        # Secondary calendars have one data owner; managing one is not owning it.
        {"id": f"hers{group}", "summary": "Hers", "accessRole": "owner",
         "dataOwner": "Alice@Old.example"},
        {"id": f"team{group}", "summary": "Team", "accessRole": "owner",
         "dataOwner": "bob@old.example"},
        # No data owner named: the role is what is left to go by.
        {"id": f"old-hers{group}", "summary": "Old hers", "accessRole": "owner"},
        {"id": f"old-team{group}", "summary": "Old team", "accessRole": "writer"},
        # Nobody's: holidays, a room, a subscribed feed.
        {"id": "en.usa#holiday@group.v.calendar.google.com", "summary": "Holidays",
         "accessRole": "reader"},
        {"id": "c_188room@resource.calendar.google.com", "summary": "Room", "accessRole": "reader"},
        {"id": "feed@import.calendar.google.com", "summary": "Feed", "accessRole": "reader"},
        {"id": "contacts@group.v.calendar.google.com", "summary": "Birthdays"},  # never listed
    ]
    refs = _google(monkeypatch, calendars, []).list_calendars(ALICE)
    assert {c.name: c.shared for c in refs} == {
        "Alice": False, "Bob": True, "Carol": True, "Hers": False, "Team": True,
        "Old hers": False, "Old team": True, "Holidays": False, "Room": False, "Feed": False,
    }
    assert [c.name for c in refs if c.primary] == ["Alice"]


def test_google_events_carry_their_organizer_and_their_conference_link(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    start = {"dateTime": "2027-01-12T10:00:00-05:00", "timeZone": "America/New_York"}

    def event(eid: str, **fields: Any) -> dict[str, Any]:
        return {"id": eid, "summary": eid, "start": start, "end": start, **fields}

    team = {"email": "team@group.calendar.google.com", "displayName": "Team", "self": True}
    events = [
        event("plain", organizer={"email": "bob@old.example", "displayName": "Bob"}),
        event("unnamed", organizer={"email": "bob@old.example"}),
        # On a secondary calendar the organizer is the calendar: who put it there?
        event("on-team", organizer=team, creator={"email": "carol@old.example"}),
        event("nobody", organizer=team),
        event("teams", organizer={"email": "bob@old.example"}, conferenceData={
            "conferenceSolution": {"key": {"type": "addOn"}, "name": "Microsoft Teams"},
            "entryPoints": [
                {"entryPointType": "phone", "uri": "tel:+1-555-0100"},
                {"entryPointType": "more", "uri": "https://dialin.teams.microsoft.com/x"},
                {"entryPointType": "video", "uri": JOIN},
            ],
        }),
        event("meet", hangoutLink="https://meet.google.com/abc-defg-hij", conferenceData={
            "entryPoints": [{"entryPointType": "video",
                             "uri": "https://meet.google.com/abc-defg-hij"}],
        }),
        event("dial-in-only", conferenceData={
            "entryPoints": [{"entryPointType": "phone", "uri": "tel:+1-555-0100"}, "junk"],
        }),
        {"id": "dropped", "status": "cancelled", "recurringEventId": "plain"},
    ]
    src = _google(monkeypatch, [], events)
    found = {
        e.source_id: (e.organizer, e.online_meeting_url)
        for e in src.iter_events(ALICE, CalendarRef("alice@old.example", "Alice"), None)
    }
    bob = {"name": "Bob", "address": "bob@old.example"}
    assert found == {
        "plain": (bob, ""),
        "unnamed": ({"name": "bob@old.example", "address": "bob@old.example"}, ""),
        "on-team": ({"name": "carol@old.example", "address": "carol@old.example"}, ""),
        "nobody": (None, ""),
        "teams": ({"name": "bob@old.example", "address": "bob@old.example"}, JOIN),
        "meet": (None, "https://meet.google.com/abc-defg-hij"),
        "dial-in-only": (None, ""),
        "dropped": (None, ""),
    }
    # Neither is part of the body that would be posted.
    bodies = [e.graph_body for e in src.iter_events(ALICE, CalendarRef("c", "c"), None)]
    assert all("organizer" not in body and "onlineMeeting" not in body for body in bodies)


def test_microsoft_365_events_carry_their_organizer_and_their_join_link() -> None:
    events = [
        {"id": "E1", "subject": "Review", "isOrganizer": False,
         "organizer": {"emailAddress": {"name": "Bob", "address": "bob@old.example"}},
         "isOnlineMeeting": True, "onlineMeetingProvider": "teamsForBusiness",
         "onlineMeeting": {"joinUrl": JOIN},
         "attendees": [_attendee("alice@old.example")]},
        {"id": "E2", "subject": "Older", "onlineMeetingUrl": "https://old.example/join",
         "organizer": {"emailAddress": {"address": "bob@old.example"}}},
        {"id": "E3", "subject": "Dentist", "organizer": None, "onlineMeeting": None},
    ]

    class _GC:
        def get(self, path: str, **kwargs: Any) -> dict[str, Any]:
            return {"id": "UID"}

        def paginate(self, path: str, **kwargs: Any) -> Any:
            yield events

    src = M365Source(
        Microsoft365SourceConfig(tenant_id="t", client_id="c"),
        lambda: _GC(),  # type: ignore[arg-type, return-value]
    )
    found = {
        e.source_id: (e.organizer, e.online_meeting_url, sorted(e.graph_body))
        for e in src.iter_events(ALICE, CalendarRef("cal", "Calendar"), None)
    }
    assert found == {
        "E1": ({"name": "Bob", "address": "bob@old.example"}, JOIN, ["attendees", "subject"]),
        "E2": ({"name": "bob@old.example", "address": "bob@old.example"},
               "https://old.example/join", ["subject"]),
        "E3": (None, "", ["subject"]),
    }
