from __future__ import annotations

import logging
from typing import Any

from sqlalchemy import select

from ..connectors.base import CalendarRef, SourceEvent
from ..context import JobContext
from ..microsoft.calendar import (
    create_event,
    delete_event,
    ensure_calendar,
    find_instance,
    has_attendees,
    patch_event,
)
from ..microsoft.graph_client import GraphClient
from ..state.db import (
    get_dest_id,
    get_item_state,
    session_scope,
    upsert_item,
)
from ..state.models import ItemMap
from ..transform.appointments import as_appointment, treatment
from ..transform.identities import IdentityMap
from .cursors import NoDeltaCursor, advance_cursor, delta_since

log = logging.getLogger(__name__)


class _Writing:
    """How one user's events are written: the body an event gets, and which
    copies at the destination are left alone.

    With `workloads.calendar.invitations: none` (`appointments`) every event is
    written without invitees, so nothing the job does sends mail. That holds
    for the copies this version creates. A copy an earlier version created is
    a meeting with invitees, organised by the mailbox owner: changing or
    deleting it would make Exchange notify them, so it is kept as it is."""

    def __init__(
        self, gc: GraphClient, ms_user_id: str, identities: IdentityMap, appointments: bool
    ) -> None:
        self._gc = gc
        self._ms_user_id = ms_user_id
        self._identities = identities
        self.appointments = appointments
        self._meetings: dict[str, bool] = {}  # dest id -> has invitees
        self.kept: list[str] = []  # source ids of events left as an earlier run made them

    def body(self, event: SourceEvent) -> dict[str, Any]:
        """The Graph body to write: source addresses rewritten to the
        destination's (so nothing references a dead source mailbox), and
        without invitees unless invitations are asked for."""
        self._identities.remap_event(event.graph_body)
        if not self.appointments:
            return event.graph_body
        organizer = dict(event.organizer) if event.organizer else None
        if organizer:
            organizer["address"] = self._identities.map_address(organizer.get("address")) or ""
        return as_appointment(
            event.graph_body, organizer=organizer, online_meeting_url=event.online_meeting_url
        )

    def keeps(self, dest_id: str, source_id: str, what: str) -> bool:
        """Whether the copy at `dest_id` (the event itself, or the series an
        occurrence belongs to) is a meeting an earlier run created, which is
        then left as it is. Asked of the destination, once per event."""
        if not self.appointments:
            return False
        if dest_id not in self._meetings:
            self._meetings[dest_id] = has_attendees(self._gc, self._ms_user_id, dest_id)
        if not self._meetings[dest_id]:
            return False
        self.kept.append(source_id)
        log.info(
            "Event %s was migrated with invitees by an earlier run: %s, since that would "
            "notify them", source_id, what,
        )
        return True


def _not_migrated(cal: CalendarRef, source_user: str) -> bool:
    """A calendar another person shared with the user is that person's: it is
    migrated with their mailbox, not copied into this one as the user's own."""
    if cal.shared:
        log.info("Calendar '%s' on %s's list belongs to someone else: not migrated",
                 cal.name, source_user)
    return cal.shared


def run_calendar(ctx: JobContext) -> None:
    ctx.require_capability("calendar")
    user = ctx.user

    if ctx.mode == "whatif":
        _whatif_calendar(ctx)
        return

    gc = ctx.dest_gc
    assert gc is not None, "GraphClient required outside whatif mode"

    ms_user = gc.get(f"/users/{user.dest_id}", params={"$select": "id"})
    ms_user_id: str = ms_user["id"]

    writing = _Writing(
        gc, ms_user_id, IdentityMap(ctx.config.users),
        appointments=ctx.config.workloads.calendar.invitations == "none",
    )

    unseeded: list[str] = []
    for cal in ctx.source.list_calendars(user):
        if _not_migrated(cal, user.source_id):
            continue
        key = f"calendar:{cal.cal_id}"
        try:
            since = delta_since(ctx, key, f"calendar '{cal.name}'", "calendar")
        except NoDeltaCursor:
            # Never read by a full pass (or created since): keep going with the
            # other calendars, then fail the run so it is not mistaken for done.
            unseeded.append(cal.name)
            continue
        ms_cal_id = ensure_calendar(gc, ms_user_id, cal.name)

        failures = 0
        exceptions: list[SourceEvent] = []
        events = ctx.track(ctx.source.iter_events(user, cal, since), key)
        while True:
            # Advance the generator inside the try: a connector/transform error
            # on one event must not abort the remaining calendars. A generator
            # is dead after raising, so enumeration of *this* calendar stops,
            # but the failure is counted and the cursor stays put.
            try:
                event = next(events)
            except StopIteration:
                break
            except Exception as exc:  # noqa: BLE001 - connector enumeration failed
                failures += 1
                log.error("Event enumeration failed for %s calendar %s: %s",
                          user.source_id, cal.name, exc)
                break

            with session_scope() as s:
                state = get_item_state(s, user.source_id, key, event.source_id)
            done = state is not None and state.status == "done"
            # Full pass: a done item is skipped (idempotency) unless the source
            # now reports it cancelled. Delta: the source says it changed, so it
            # flows on to the update-in-place path below.
            if done and ctx.mode != "delta" and not event.is_cancelled:
                continue
            if event.master_source_id:
                # Modified/cancelled single occurrence of a recurring series —
                # defer until after the pass so its master exists at the
                # destination, then apply it onto the migrated series.
                exceptions.append(event)
                continue
            # A recorded dest_id means the event exists at the destination (even
            # after a failed update): PATCH it, never create a duplicate.
            dest_existing = state.dest_id if state else None
            try:
                if event.is_cancelled:
                    _handle_cancelled(
                        gc, ms_user_id, user.source_id, key, event.source_id, writing
                    )
                    continue
                if done and event.source_hash and state and state.source_hash == event.source_hash:
                    continue  # change marker unchanged since it was migrated
                body = writing.body(event)
                if dest_existing:
                    if writing.keeps(dest_existing, event.source_id, "not updated"):
                        continue
                    patch_event(gc, ms_user_id, dest_existing, body)
                    dest_id = dest_existing
                else:
                    dest_id = create_event(gc, ms_user_id, ms_cal_id, body)
                with session_scope() as s:
                    upsert_item(
                        s, user.source_id, key, event.source_id,
                        dest_id=dest_id, status="done", source_hash=event.source_hash or None,
                    )
            except Exception as exc:
                failures += 1
                log.error("Failed event %s for %s: %s", event.source_id, user.source_id, exc)
                with session_scope() as s:
                    upsert_item(
                        s, user.source_id, key, event.source_id,
                        dest_id=dest_existing, source_hash=state.source_hash if state else None,
                        status="failed", last_error=str(exc),
                    )

        for exc_event in exceptions:
            if not _apply_exception(gc, ms_user_id, user.source_id, key, exc_event, writing):
                failures += 1

        advance_cursor(ctx, key, failures, f"event(s) in calendar '{cal.name}'")

    if writing.kept:
        log.warning(
            "%d event(s) of %s were left as an earlier run created them, with their "
            "invitees: changing or deleting those copies would notify the invitees",
            len(writing.kept), user.source_id,
        )
    if unseeded:
        raise NoDeltaCursor(
            f"no sync cursor for calendar(s) {', '.join(repr(n) for n in unseeded)} of "
            f"{user.source_id}: no full pass has read them (new calendars included), so the "
            f"delta skipped them. Run `migrator calendar --user {user.source_id}` first."
        )


def _whatif_calendar(ctx: JobContext) -> None:
    import migrator as _pkg

    manifest = _pkg._current_manifest
    assert manifest is not None, "ManifestWriter must be set in whatif mode"
    user = ctx.user
    appointments = ctx.config.workloads.calendar.invitations == "none"

    for cal in ctx.source.list_calendars(user):
        if _not_migrated(cal, user.source_id):
            continue
        events = ctx.track(ctx.source.iter_events(user, cal, None), f"calendar:{cal.cal_id}")
        for event in events:
            note = "cancelled" if event.is_cancelled else event.notes
            if appointments and not event.is_cancelled:
                # What becomes of the invitees: nobody is invited in this mode.
                changed = treatment(event.graph_body, event.online_meeting_url)
                note = "; ".join(part for part in (note, changed) if part)
            manifest.add(
                source_user=user.source_id,
                dest_user=user.dest_id,
                workload="calendar",
                source_id=event.source_id,
                source_path=cal.name,
                name=event.subject,
                modified_time=event.modified_time,
                action="skip" if event.is_cancelled else "migrate",
                notes=note,
            )


def _apply_exception(
    gc: GraphClient,
    ms_user_id: str,
    source_user: str,
    workload_key: str,
    event: SourceEvent,
    writing: _Writing | IdentityMap,
) -> bool:
    """Apply one modified/cancelled occurrence onto the migrated series.

    The destination occurrence is located via the series master's instances
    around the original start, then PATCHed (modified) or DELETEd (cancelled).
    A series an earlier run created with invitees is left as it is (see
    `_Writing`). Returns False on failure so the caller holds back the sync
    cursor. Handed an `IdentityMap` alone, the occurrence is written with its
    attendees, as with `invitations: all`."""
    if isinstance(writing, IdentityMap):
        writing = _Writing(gc, ms_user_id, writing, appointments=False)
    with session_scope() as s:
        master_dest = get_dest_id(s, source_user, workload_key, event.master_source_id)
        state = get_item_state(s, source_user, workload_key, event.source_id)
    if (
        state is not None and state.status == "done"
        and event.source_hash and state.source_hash == event.source_hash
    ):
        return True  # already applied and unchanged since (delta re-emit)
    try:
        if not master_dest:
            raise RuntimeError(f"series master {event.master_source_id} is not migrated")
        if not event.original_start:
            raise RuntimeError("occurrence carries no originalStartTime to match on")
        if writing.keeps(master_dest, event.source_id, "this occurrence was not changed"):
            return True
        instance_id = find_instance(gc, ms_user_id, master_dest, event.original_start)
        if not instance_id:
            if event.is_cancelled:
                # Nothing to delete — the occurrence is already gone (e.g. a
                # prior run deleted it but crashed before recording it).
                with session_scope() as s:
                    upsert_item(s, source_user, workload_key, event.source_id, status="skipped")
                return True
            raise RuntimeError("no matching occurrence in the destination series")
        if event.is_cancelled:
            delete_event(gc, ms_user_id, instance_id)
        else:
            patch_event(gc, ms_user_id, instance_id, writing.body(event))
        with session_scope() as s:
            upsert_item(
                s, source_user, workload_key, event.source_id,
                dest_id=instance_id, status="done", source_hash=event.source_hash or None,
            )
        return True
    except Exception as exc:
        log.error("Failed recurrence exception %s: %s", event.source_id, exc)
        with session_scope() as s:
            upsert_item(
                s, source_user, workload_key, event.source_id,
                status="failed", last_error=str(exc),
            )
        return False


def _handle_cancelled(
    gc: GraphClient,
    ms_user_id: str,
    source_user: str,
    workload_key: str,
    event_id: str,
    writing: _Writing,
) -> None:
    with session_scope() as s:
        row = s.execute(
            select(ItemMap).where(
                ItemMap.user_email == source_user,
                ItemMap.workload == workload_key,
                ItemMap.source_id == event_id,
                ItemMap.status == "done",
            )
        ).scalar_one_or_none()
        if row and row.dest_id:
            try:
                if writing.keeps(row.dest_id, event_id, "not deleted"):
                    return
                delete_event(gc, ms_user_id, row.dest_id)
                row.status = "skipped"
            except Exception as exc:
                log.warning("Could not delete cancelled event %s: %s", event_id, exc)
