"""Graph event bodies that invite nobody.

Graph mails an invitation to every attendee of an event it creates with
attendees, from the mailbox the event is created in, and that cannot be turned
off. An event without attendees is mailed to nobody, and neither is a later
change to it or its deletion. `as_appointment` is the conversion the calendar
job applies when `workloads.calendar.invitations` is `none`: the invitees and
everything that only means something on a meeting are taken off.

One kind of event keeps a trace of who was on it: a Microsoft Teams meeting,
recognised by its join link. Its subject gets `TEAMS_PREFIX` and its body a
list of the participants, since the link keeps working for everybody who has
it while the calendar no longer says who that is. Other conference links
(Google Meet among them) are not looked at.

Pure: no I/O, and the body handed in is not changed.
"""
from __future__ import annotations

import html
import re
from typing import Any
from urllib.parse import unquote

TEAMS_PREFIX = "[TEAMS] "

# A Teams join link: the worldwide service, the consumer one and the US
# Government clouds (gov.teams.microsoft.us, dod.teams.microsoft.us).
_TEAMS_LINK = re.compile(
    r"https?://(?:[a-z0-9-]+\.)*teams\.(?:microsoft\.com|microsoft\.us|live\.com|cloud\.microsoft)"
    r"/(?:l/meetup-join|meet)/[^\s\"'<>]+",
    re.IGNORECASE,
)

# Properties that only mean something on a meeting. `attendees` is the one that
# makes Graph send mail; the others ask for an answer from invitees, or for a
# new online meeting of the mailbox's own.
_MEETING_ONLY = frozenset({
    "attendees",
    "organizer",
    "responseRequested",
    "allowNewTimeProposals",
    "isOnlineMeeting",
    "onlineMeetingProvider",
    "onlineMeeting",
    "onlineMeetingUrl",
})

_HEADING = "Participants of the original meeting (migrated without invitees):"


def teams_link(*texts: object) -> str | None:
    """The first Microsoft Teams join link in any of `texts`, or None. A link
    wrapped by a mail filter is percent-encoded inside another URL, so each
    text is also read decoded."""
    for text in texts:
        if not isinstance(text, str) or not text:
            continue
        for candidate in (text, unquote(text)):
            found = _TEAMS_LINK.search(candidate)
            if found:
                return html.unescape(found.group(0))
    return None


def _texts(body: dict[str, Any]) -> list[object]:
    """Where a join link can sit in a Graph event body."""
    content = body.get("body")
    places: list[object] = [content.get("content") if isinstance(content, dict) else None]
    for location in [body.get("location"), *(body.get("locations") or [])]:
        if isinstance(location, dict):
            places += [location.get("displayName"), location.get("locationUri")]
    return places


def _people(body: dict[str, Any], organizer: dict[str, Any] | None) -> list[str]:
    """One line per participant, the organizer first, each address once."""
    lines: list[str] = []
    seen: set[str] = set()

    def add(holder: object, role: str) -> None:
        if not isinstance(holder, dict):
            return
        address = str(holder.get("address") or "").strip()
        name = str(holder.get("name") or "").strip()
        if not address and not name:
            return
        key = (address or name).lower()
        if key in seen:
            return
        seen.add(key)
        who = f"{name} <{address}>" if name and address and name != address else address or name
        lines.append(f"{who} ({role})" if role else who)

    add(organizer, "organizer")
    for attendee in body.get("attendees") or []:
        if isinstance(attendee, dict):
            optional = attendee.get("type") == "optional"
            add(attendee.get("emailAddress"), "optional" if optional else "")
    return lines


def _with_block(
    content: dict[str, Any] | None, link: str | None, people: list[str]
) -> dict[str, Any]:
    """The event's body with the join link (when it is nowhere in the event
    yet) and the participants added below what is there."""
    content = dict(content) if isinstance(content, dict) else {"contentType": "text", "content": ""}
    text = str(content.get("content") or "")
    if str(content.get("contentType") or "").lower() == "html":
        added = ""
        if link:
            href = html.escape(link, quote=True)
            added += f'<p>Microsoft Teams meeting: <a href="{href}">{href}</a></p>'
        if people:
            items = "".join(f"<li>{html.escape(line)}</li>" for line in people)
            added += f"<p>{html.escape(_HEADING)}</p><ul>{items}</ul>"
        content["content"] = f"{text}<hr>{added}" if text.strip() else added
    else:
        parts: list[str] = []
        if link:
            parts.append(f"Microsoft Teams meeting: {link}")
        if people:
            parts.append("\n".join([_HEADING, *(f"- {line}" for line in people)]))
        added = "\n\n".join(parts)
        content["content"] = f"{text.rstrip()}\n\n----------\n{added}" if text.strip() else added
    return content


def as_appointment(
    body: dict[str, Any],
    *,
    organizer: dict[str, Any] | None = None,
    online_meeting_url: str = "",
) -> dict[str, Any]:
    """A copy of a Graph event body that invites nobody.

    `organizer` (`{"name", "address"}`) and `online_meeting_url` are what the
    source says about the event beside the body: who organised it, and the
    link of the conference attached to it, if any. For a Teams meeting the
    subject gets `TEAMS_PREFIX` (once) and the body lists the participants; the
    join link is added to the body when it is only in `online_meeting_url`.
    Any other event loses its invitees without a trace."""
    out = {key: value for key, value in body.items() if key not in _MEETING_ONLY}
    in_event = teams_link(*_texts(body))
    link = in_event or teams_link(online_meeting_url)
    if link is None:
        return out
    subject = str(body.get("subject") or "")
    if not subject.lstrip().upper().startswith(TEAMS_PREFIX.strip()):
        out["subject"] = f"{TEAMS_PREFIX}{subject}"
    people = _people(body, organizer)
    if people or not in_event:
        out["body"] = _with_block(body.get("body"), None if in_event else link, people)
    return out


def treatment(body: dict[str, Any], online_meeting_url: str = "") -> str:
    """What `as_appointment` does to this event, in a few words, for the
    whatif manifest; "" for an event it leaves as it is."""
    invited = len(_people(body, None))
    if teams_link(*_texts(body), online_meeting_url):
        return f"marked {TEAMS_PREFIX.strip()}, {invited} participant(s) listed, nobody invited"
    return f"{invited} invitee(s) left off" if invited else ""
