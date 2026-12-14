from __future__ import annotations

import logging
from collections.abc import Iterator
from datetime import UTC, datetime, timedelta
from typing import Any

import httpx

from .graph_client import GraphClient

log = logging.getLogger(__name__)


def ensure_calendar(gc: GraphClient, ms_user_id: str, name: str) -> str:
    """Return Graph calendar ID, creating it if absent."""
    cals = gc.get(f"/users/{ms_user_id}/calendars")
    for cal in cals.get("value", []):
        if cal["name"] == name:
            return cal["id"]
    created = gc.post(
        f"/users/{ms_user_id}/calendars",
        user_key=ms_user_id,
        json={"name": name},
    )
    return created["id"]


def create_event(
    gc: GraphClient,
    ms_user_id: str,
    calendar_id: str,
    event_body: dict[str, Any],
) -> str:
    result = gc.post(
        f"/users/{ms_user_id}/calendars/{calendar_id}/events",
        user_key=ms_user_id,
        json=event_body,
    )
    return result["id"]


def patch_event(
    gc: GraphClient,
    ms_user_id: str,
    event_id: str,
    patch_body: dict[str, Any],
) -> None:
    gc.patch(
        f"/users/{ms_user_id}/events/{event_id}",
        user_key=ms_user_id,
        json=patch_body,
    )


def delete_event(gc: GraphClient, ms_user_id: str, event_id: str) -> None:
    gc.delete(f"/users/{ms_user_id}/events/{event_id}", user_key=ms_user_id)


def has_attendees(gc: GraphClient, ms_user_id: str, event_id: str) -> bool:
    """Whether an event at the destination has invitees, i.e. is a meeting:
    changing or deleting it as its organizer makes Exchange notify them."""
    event = gc.get(
        f"/users/{ms_user_id}/events/{event_id}",
        user_key=ms_user_id,
        params={"$select": "id,attendees"},
    )
    return bool(event.get("attendees"))


# ── what `migrator dedupe-calendar` asks of a destination mailbox ───────────── #

# Every name here is a property of the v1.0 `calendar` / `event` resource. Only
# what is compared or shown is asked for: a full event is its whole body.
_CALENDAR_PROPERTIES = "id,name,owner,isDefaultCalendar,canEdit"
LISTED_EVENT_PROPERTIES = (
    "id,subject,start,end,isAllDay,type,recurrence,location,bodyPreview,"
    "attendees,organizer,isOrganizer,createdDateTime,iCalUId"
)
_CALENDAR_PAGE = 100
_EVENT_PAGE = 50


def _owner_address(calendar: dict[str, Any]) -> str:
    owner = calendar.get("owner")
    address = owner.get("address") if isinstance(owner, dict) else None
    return address.strip().lower() if isinstance(address, str) else ""


def own_calendars(gc: GraphClient, ms_user_id: str) -> tuple[list[tuple[str, str]], int]:
    """(id, name) of every calendar that is this mailbox's own and can be
    written to, and how many on its list are neither.

    A calendar's `owner` is the user for one they created and the sharer for
    one shared with them; the default calendar is always their own. The events
    of a shared calendar are in the other person's mailbox, so nothing here
    may be removed through this one."""
    calendars: list[dict[str, Any]] = []
    for page in gc.paginate(
        f"/users/{ms_user_id}/calendars",
        user_key=ms_user_id,
        params={"$top": str(_CALENDAR_PAGE), "$select": _CALENDAR_PROPERTIES},
    ):
        calendars.extend(page)
    mine = next((_owner_address(c) for c in calendars if c.get("isDefaultCalendar")), "")
    own: list[tuple[str, str]] = []
    for calendar in calendars:
        owner = _owner_address(calendar)
        if (mine and owner and owner != mine) or calendar.get("canEdit") is False:
            continue
        own.append((str(calendar["id"]), str(calendar.get("name") or calendar["id"])))
    return own, len(calendars) - len(own)


def iter_calendar_events(
    gc: GraphClient,
    ms_user_id: str,
    calendar_id: str,
    properties: str = LISTED_EVENT_PROPERTIES,
) -> Iterator[dict[str, Any]]:
    """The events of one calendar, `properties` of each: single events and
    series masters, which is what Graph lists (occurrences and exceptions are
    only reached through their series). Start and end are in UTC, since no
    `Prefer: outlook.timezone` is sent.

    The listing is paged by position while the calendar stays in use, so an
    event can come back on two pages: callers must tell events apart by `id`."""
    for page in gc.paginate(
        f"/users/{ms_user_id}/calendars/{calendar_id}/events",
        user_key=ms_user_id,
        params={"$top": str(_EVENT_PAGE), "$select": properties},
    ):
        yield from page


def event_invitees(
    gc: GraphClient, ms_user_id: str, event_id: str, *, series: bool = False
) -> tuple[int, int] | None:
    """(invitees of the event, changed occurrences of it that have invitees),
    as the destination has it now; None when there is no event at that id.

    Both must be 0 before an event may be deleted without anybody being
    notified. A series can have nobody on it and still have one occurrence
    somebody was invited to, and deleting the series deletes that occurrence:
    with `series` its exceptions are asked for too, in the one request Graph
    documents for them (`event: get`, "Expand a series master event" — each
    comes back with its id and the selected properties that apply to it)."""
    params = {"$select": "id,attendees"}
    if series:
        params = {
            "$select": "id,attendees,exceptionOccurrences",
            "$expand": "exceptionOccurrences",
        }
    try:
        event = gc.get(
            f"/users/{ms_user_id}/events/{event_id}",
            user_key=ms_user_id,
            params=params,
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return None
        raise
    # An exception that comes back without the property is not known to have
    # nobody on it, so it counts.
    occurrences = sum(
        1 for o in event.get("exceptionOccurrences") or [] if o.get("attendees", True)
    )
    return len(event.get("attendees") or []), occurrences


def delete_event_if_there(gc: GraphClient, ms_user_id: str, event_id: str) -> bool:
    """Delete an event. False when there is no event at that id any more,
    which leaves nothing to do."""
    try:
        gc.delete(
            f"/users/{ms_user_id}/events/{event_id}",
            user_key=ms_user_id,
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return False
        raise
    return True


def decline_without_response(gc: GraphClient, ms_user_id: str, event_id: str) -> bool:
    """Decline an invitation in an invitee's calendar and tell its organizer
    nothing. False when there is no event at that id any more.

    `sendResponse` is what keeps it quiet: Graph's `event: decline` page has
    "true if a response is to be sent to the organizer; otherwise, false",
    default true. This is the documented way to take an invitation off an
    invitee's calendar; what a DELETE of one does is not on any page. The page
    does not say where a declined event goes (Exchange takes it off the
    calendar unless the mailbox is set to keep declined events)."""
    try:
        gc.post(
            f"/users/{ms_user_id}/events/{event_id}/decline",
            user_key=ms_user_id,
            json={"sendResponse": False},
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code == 404:
            return False
        raise
    return True


def find_instance(
    gc: GraphClient,
    ms_user_id: str,
    master_event_id: str,
    original_start: str,
) -> str | None:
    """Locate the occurrence of a recurring series that started at
    `original_start` (source-side originalStartTime — full ISO with offset for
    timed events, bare "YYYY-MM-DD" for all-day). Used to apply modified /
    cancelled single occurrences onto the migrated series."""
    if len(original_start) == 10:  # all-day
        window_start = f"{original_start}T00:00:00Z"
        window_end = f"{original_start}T23:59:59Z"
    else:
        target = _to_utc(original_start)
        if target is None:
            return None
        window_start = (target - timedelta(days=1)).strftime("%Y-%m-%dT%H:%M:%SZ")
        window_end = (target + timedelta(days=1)).strftime("%Y-%m-%dT%H:%M:%SZ")

    data = gc.get(
        f"/users/{ms_user_id}/events/{master_event_id}/instances",
        user_key=ms_user_id,
        params={
            "startDateTime": window_start,
            "endDateTime": window_end,
            "$select": "id,start,originalStart",
            "$top": 50,
        },
    )
    for inst in data.get("value", []):
        if _instance_matches(inst, original_start):
            return str(inst["id"])
    return None


def _instance_matches(inst: dict[str, Any], original_start: str) -> bool:
    start = (inst.get("start") or {}).get("dateTime", "")
    if len(original_start) == 10:  # all-day: date equality is enough
        return start[:10] == original_start
    target = _to_utc(original_start)
    if target is None:
        return False
    # Prefer originalStart (stable even if the occurrence was already patched
    # to a new time on a prior run); fall back to the current start.
    for candidate in (inst.get("originalStart", ""), start):
        if candidate and _to_utc(candidate) == target:
            return True
    return False


def _to_utc(value: str) -> datetime | None:
    """Graph emits instance starts as naive-UTC with 7 fractional digits
    ("2026-03-10T16:00:00.0000000") and originalStart as "...Z"; the source
    side carries an offset. Normalize all three to aware-UTC for comparison."""
    try:
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=UTC)
    return dt.astimezone(UTC)
