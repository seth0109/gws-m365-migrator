"""Find, and on request remove, duplicate events in destination calendars
(`migrator dedupe-calendar`).

It reads the calendars themselves and nothing else, so it finds duplicates
however they got there: a second full pass after the state of the first was
lost, an event its owner entered again by hand.

**What counts as a duplicate.** Two events are the same event when they are in
the *same calendar* and agree on every one of: subject, start, end, all-day or
not, single event or series (and for a series its whole recurrence), location,
and the beginning of the text (`bodyPreview`). An event has no identifier that
survives being written twice (each copy gets its own `iCalUId`), so everything
a person would tell two events apart by is compared:

- across calendars the same event is normal: a team calendar next to one's own;
- two different appointments can share a subject and an hour, so the place and
  the text have to agree as well;
- an event without a subject is never matched.

**Which copies stay.** A message can be put aside in Deleted Items; an event
cannot. The only way to take one out of a calendar is to delete it, and
Graph's `event: delete` page does not say that a deleted event can be brought
back. So a copy is only ever deleted when nothing depends on it:

- a copy **with invitees** always stays. Deleting a meeting from its
  organizer's calendar sends every invitee a cancellation (same page) and
  nothing turns that off; what deleting an invitation someone else sent does
  is not documented, so that is not done either. The same holds for a series
  nobody is on that has one changed occurrence with invitees;
- a copy **the state database records** always stays: the calendar job
  addresses that id when the source event changes, and fails the event when
  the copy is gone;
- of the copies that are neither, the oldest stays — and none of them when a
  copy of the first two kinds is there, since that one is the event.

Copies of the first two kinds that are there twice are listed and left: they
are duplicates this command cannot remove.

**What happens to the others.** With `delete=True` each is asked for once more
(does it still exist, has nobody been invited since) and then deleted; without
it the same questions are asked, the same list is produced, and nothing is
changed. Only the destination tenant is contacted, and the state database is
read, never written.
"""
from __future__ import annotations

import json
import logging
from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import httpx

from .config import Config, UserMapping
from .listing import DetailWriter
from .microsoft.calendar import (
    delete_event_if_there,
    event_invitees,
    iter_calendar_events,
    own_calendars,
)
from .microsoft.graph_client import GraphClient
from .microsoft.mailbox import Mailbox, resolve_mailboxes
from .state.db import recorded_event_ids, session_scope

log = logging.getLogger(__name__)

KEEP = "keep"
KEPT_INVITEES = "kept: has invitees"
KEPT_RECORDED = "kept: recorded as a migrated copy"
REMOVE = "remove"  # without delete=True: would be deleted
REMOVED = "removed"  # deleted
GONE = "gone"  # no event at that id any more
FAILED = "failed"  # could not be asked for again, or the delete was refused

# What becomes of a copy beyond the one that stays, in the order they are reported.
OUTCOMES = (REMOVE, REMOVED, GONE, KEPT_INVITEES, KEPT_RECORDED, FAILED)

IS_RECORDED = "is the copy the migration recorded"
HAS_INVITEES = "has invitees"
IS_OLDEST = "is the oldest copy"

ORGANISED_HERE = "a meeting this mailbox organises: deleting it sends its invitees a cancellation"
INVITED_HERE = "an invitation from someone else: not deleted"
STILL_ADDRESSED = "the calendar job updates this copy when the source event changes"

# Graph lists these two; an occurrence or an exception is part of its series.
_COMPARED_TYPES = ("singleInstance", "seriesMaster")

CSV_COLUMNS = [
    "dest_user",
    "calendar",
    "action",
    "why",
    "subject",
    "start",
    "end",
    "all_day",
    "recurring",
    "invitees",
    "organizer",
    "is_organizer",
    "created",
    "recorded",
    "ical_uid",
    "event_id",
]


@dataclass
class Copy:
    """One of several events in a calendar that are the same event."""

    id: str
    subject: str
    start: str  # UTC, as Graph lists it
    end: str
    all_day: bool
    recurring: bool  # a series: its changed occurrences count too
    invitees: int
    organizer: str
    is_organizer: bool | None  # None: Graph did not say
    created: str
    ical_uid: str
    recorded: bool = False  # the state database has it as a migrated copy


@dataclass
class CalendarDedupeResult:
    """What `dedupe_calendars` found and did, for the CLI to report."""

    mailboxes: int = 0  # accounts read to the end
    calendars: int = 0  # calendars read in them
    calendars_skipped: int = 0  # someone else's, or read-only: not read
    events: int = 0  # events listed
    duplicated: int = 0  # events that are in a calendar more than once
    extra: int = 0  # the copies beyond the one that stays
    # What became of each of those, by action (see OUTCOMES).
    outcomes: Counter[str] = field(default_factory=Counter)
    failed_accounts: int = 0  # not found, or could not be read to the end
    # dest_id -> (events there more than once, extra copies), where there are any
    by_user: dict[str, tuple[int, int]] = field(default_factory=dict)


def _text(value: object) -> str:
    return " ".join(str(value or "").split()).casefold()


def _moment(value: object) -> tuple[str, str]:
    moment = value if isinstance(value, dict) else {}
    return str(moment.get("dateTime") or ""), str(moment.get("timeZone") or "")


def _location(event: dict[str, Any]) -> str:
    location = event.get("location")
    return str(location.get("displayName") or "") if isinstance(location, dict) else ""


def duplicate_groups(events: Iterable[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    """The events of one calendar that are there more than once, one list for
    each such event (see the module text for the rule).

    A listing can return the same event twice; it is one event. Matching on
    anything but `id` there would call an event its own duplicate."""
    distinct: dict[str, dict[str, Any]] = {}
    for event in events:
        distinct.setdefault(str(event["id"]), event)
    groups: dict[tuple[Any, ...], list[dict[str, Any]]] = {}
    for event in distinct.values():
        subject = _text(event.get("subject"))
        start = _moment(event.get("start"))
        if not subject or not start[0] or event.get("type") not in _COMPARED_TYPES:
            continue
        recurrence = event.get("recurrence")
        key = (
            subject,
            start,
            _moment(event.get("end")),
            bool(event.get("isAllDay")),
            event.get("type"),
            json.dumps(recurrence, sort_keys=True) if recurrence else "",
            _text(_location(event)),
            _text(event.get("bodyPreview")),
        )
        groups.setdefault(key, []).append(event)
    return [group for group in groups.values() if len(group) > 1]


def settle(copies: list[Copy]) -> list[tuple[Copy, str, str]]:
    """What becomes of each copy of one event, as (copy, action, why): the
    copy that stays first. A copy marked REMOVE has no invitees in the listing
    and no record; whether it is deleted is decided when it is asked for
    again (`_remove`)."""
    ranked = sorted(copies, key=lambda c: (not c.recorded, not c.invitees, c.created, c.id))
    keep = ranked[0]
    why = IS_RECORDED if keep.recorded else HAS_INVITEES if keep.invitees else IS_OLDEST
    settled = [(keep, KEEP, why)]
    for copy in ranked[1:]:
        if copy.invitees:
            reason = INVITED_HERE if copy.is_organizer is False else ORGANISED_HERE
            settled.append((copy, KEPT_INVITEES, reason))
        elif copy.recorded:
            settled.append((copy, KEPT_RECORDED, STILL_ADDRESSED))
        else:
            settled.append((copy, REMOVE, ""))
    return settled


def dedupe_calendars(
    config: Config,
    gc: GraphClient,
    users: list[UserMapping] | None = None,
    *,
    delete: bool = False,
    detail: Path | None = None,
) -> CalendarDedupeResult:
    """List the duplicate events in the calendars of `users` (all mappings
    when None) and what becomes of each copy; with `delete`, delete the copies
    nothing depends on. `detail` is the CSV the list is written to."""
    result = CalendarDedupeResult()
    with DetailWriter(detail, CSV_COLUMNS) as rows:
        mailboxes, result.failed_accounts = resolve_mailboxes(config, gc, users)
        for mailbox in mailboxes:
            log.info("Reading the calendars of %s", mailbox.dest_id)
            before = (result.duplicated, result.extra)
            try:
                calendars = _dedupe_mailbox(gc, mailbox, delete, rows, result)
            except httpx.HTTPError as exc:
                # GraphClient has logged Graph's answer; this says whose calendars.
                result.failed_accounts += 1
                log.error(
                    "The calendars of %s could not be read to the end: %s",
                    mailbox.dest_id, str(exc).splitlines()[0],
                )
                continue
            finally:
                found = (result.duplicated - before[0], result.extra - before[1])
                if found[1]:
                    result.by_user[mailbox.dest_id] = found
            result.mailboxes += 1
            log.info(
                "%s: %d calendar(s) read, %d event(s) there more than once, %d extra copy(ies)",
                mailbox.dest_id, calendars, *found,
            )
    return result


def _dedupe_mailbox(
    gc: GraphClient,
    mailbox: Mailbox,
    delete: bool,
    rows: DetailWriter,
    result: CalendarDedupeResult,
) -> int:
    """One mailbox, calendar by calendar; returns the number of calendars read."""
    uid = mailbox.account_id
    recorded: set[str] = set()
    with session_scope() as session:
        for name in mailbox.state_names:
            recorded |= recorded_event_ids(session, name)
    calendars, skipped = own_calendars(gc, uid)
    result.calendars_skipped += skipped
    unrecorded = 0  # copies that go while the state database knows none of this account's
    for calendar_id, calendar in calendars:
        distinct: dict[str, dict[str, Any]] = {}
        for event in iter_calendar_events(gc, uid, calendar_id):
            distinct.setdefault(str(event["id"]), event)
        result.calendars += 1
        result.events += len(distinct)
        log.debug("%s: %s: %d event(s)", mailbox.dest_id, calendar, len(distinct))
        for group in duplicate_groups(distinct.values()):
            copies = [_copy(event, recorded) for event in group]
            settled = _settled(gc, uid, copies, delete)
            if settled is None:  # the others were deleted while this ran
                continue
            result.duplicated += 1
            result.extra += len(settled) - 1
            for copy, action, why in settled:
                if action == REMOVE:
                    action, why = _remove(gc, mailbox, calendar, copy, delete)
                    unrecorded += action in (REMOVE, REMOVED)
                if action != KEEP:
                    result.outcomes[action] += 1
                _row(rows, mailbox, calendar, copy, action, why)
    if unrecorded and not recorded:
        log.warning(
            "%s: the state database has no event of this account on record, so nothing says "
            "which copies the migration made and the oldest of each stays. If this account's "
            "calendar was migrated, check that this is the folder those runs were made in.",
            mailbox.dest_id,
        )
    return len(calendars)


def _settled(
    gc: GraphClient, uid: str, copies: list[Copy], delete: bool
) -> list[tuple[Copy, str, str]] | None:
    """`settle`, and before anything is deleted next to it, a look whether the
    copy that is to stay is still there: its owner may have deleted it since
    the listing, and then the next one stays. None when that leaves a single
    copy, which is no duplicate."""
    while len(copies) > 1:
        settled = settle(copies)
        keep = settled[0][0]
        if not delete or not any(action == REMOVE for _, action, _ in settled):
            return settled
        if event_invitees(gc, uid, keep.id) is not None:
            return settled
        copies = [copy for copy in copies if copy is not keep]
    return None


def _copy(event: dict[str, Any], recorded: set[str]) -> Copy:
    organizer = event.get("organizer")
    address = organizer.get("emailAddress") if isinstance(organizer, dict) else None
    is_organizer = event.get("isOrganizer")
    return Copy(
        id=str(event["id"]),
        subject=str(event.get("subject") or ""),
        start=_moment(event.get("start"))[0],
        end=_moment(event.get("end"))[0],
        all_day=bool(event.get("isAllDay")),
        recurring=event.get("type") == "seriesMaster",
        invitees=len(event.get("attendees") or []),
        organizer=str(address.get("address") or "") if isinstance(address, dict) else "",
        is_organizer=is_organizer if isinstance(is_organizer, bool) else None,
        created=str(event.get("createdDateTime") or ""),
        ical_uid=str(event.get("iCalUId") or ""),
        recorded=str(event["id"]) in recorded,
    )


def _remove(
    gc: GraphClient, mailbox: Mailbox, calendar: str, copy: Copy, delete: bool
) -> tuple[str, str]:
    """Ask for one extra copy again and, with `delete`, delete it when it
    still has nobody on it. A refusal is that copy's outcome and the run goes
    on."""
    uid = mailbox.account_id
    try:
        now = event_invitees(gc, uid, copy.id, series=copy.recurring)
        if now is None:
            return GONE, "deleted since it was listed"
        invitees, occurrences = now
        if invitees:
            return KEPT_INVITEES, "has invitees now"
        if occurrences:
            return KEPT_INVITEES, f"{occurrences} changed occurrence(s) of the series have invitees"
        if not delete:
            return REMOVE, "would be deleted: no invitees, and not a copy the migration recorded"
        if not delete_event_if_there(gc, uid, copy.id):
            return GONE, "deleted since it was listed"
    except httpx.HTTPError as exc:
        reason = str(exc).splitlines()[0]
        log.error(
            "Could not %s a copy of '%s' (%s) in calendar '%s' of %s: %s",
            "delete" if delete else "check", copy.subject, copy.start, calendar,
            mailbox.dest_id, reason,
        )
        return FAILED, reason
    # The log is the record of what was deleted, next to the CSV.
    log.info(
        "Deleted a duplicate of '%s' (%s) from calendar '%s' of %s: %s",
        copy.subject, copy.start, calendar, mailbox.dest_id, copy.id,
    )
    return REMOVED, "deleted"


def _row(
    rows: DetailWriter, mailbox: Mailbox, calendar: str, copy: Copy, action: str, why: str
) -> None:
    rows.add(
        dest_user=mailbox.dest_id,
        calendar=calendar,
        action=action,
        why=why,
        subject=copy.subject,
        start=copy.start,
        end=copy.end,
        all_day="yes" if copy.all_day else "no",
        recurring="yes" if copy.recurring else "no",
        invitees=copy.invitees,
        organizer=copy.organizer,
        is_organizer="" if copy.is_organizer is None else "yes" if copy.is_organizer else "no",
        created=copy.created,
        recorded="yes" if copy.recorded else "no",
        ical_uid=copy.ical_uid,
        event_id=copy.id,
    )
