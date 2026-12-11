"""The invitation mail migrated calendars would cause, counted from the source alone.

Graph cannot create a meeting quietly: an event created with attendees is
mailed to every one of them as an invitation, from the mailbox it was created
in (see TODO.md). `InviteReport.collect` is a whatif-mode job function that
reads the calendars and events the calendar job would read and works out, per
event, who would be mailed, by whom, and whether that address is outside the
organisation. Nothing is written to either tenant.

By default only **upcoming meetings the migrated user organises** are counted:
the ones an invitation could sensibly be sent for. `all_events=True` counts
what `calendar_job` does with `workloads.calendar.invitations: all`, which is
every event it creates, past ones and ones other people organised included;
that figure is kept either way (`everything`) so the two can be put side by
side. With `invitations: none`, the default, the job invites nobody and sends
none of this: the numbers then say what inviting would have cost. A calendar
that belongs to someone else is not read, as the job does not migrate it.

- an event that would be created with attendees is one **invitation** per
  attendee. Every copy counts: a meeting that sits in five migrated calendars
  is created five times, each time with that mailbox as its organizer.
- a changed occurrence of a recurring series is PATCHed onto the migrated
  series (an **update** to its attendees) and a deleted one is removed from it
  (a **cancellation** to the series' attendees). Exchange decides whether such
  a change is worth a notice, so these two are upper bounds.

"Upcoming" is read off the Graph body the job would post: a single event that
starts at or after `after`, or a series that can still have an occurrence then.
A series limited to a number of occurrences is not expanded: its end is an
upper bound, so one that ended recently can still be counted.

The state database is not consulted: events an earlier pass already migrated
are counted too.
"""
from __future__ import annotations

import csv
import threading
from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import UTC, date, datetime, timedelta, tzinfo
from pathlib import Path
from typing import IO, Any
from zoneinfo import ZoneInfo

from .config import Config, GoogleWorkspaceSourceConfig, UserMapping
from .connectors.base import CalendarRef, SourceEvent
from .context import JobContext
from .transform.identities import IdentityMap

INVITATION = "invitation"  # an event created with attendees
UPDATE = "update"  # a changed occurrence, PATCHed onto its series
CANCELLATION = "cancellation"  # a deleted occurrence, removed from its series
KINDS = (INVITATION, UPDATE, CANCELLATION)

# Why an event that would mail someone is left out of the default count.
NOT_ORGANIZER = "organised by someone else"
ORGANIZER_UNKNOWN = "with no organizer the source could name"
NO_START = "with no start time"
PAST = "in the past"
REASONS = (PAST, NOT_ORGANIZER, ORGANIZER_UNKNOWN, NO_START)

# One row per email: who would send it, to whom, about what. The `_source`
# columns are the addresses as the source has them; the `_dest` columns are
# the mailbox it would be sent from and the address it would be sent to.
CSV_COLUMNS = [
    "sender_source",
    "sender_dest",
    "recipient_source",
    "recipient_dest",
    "recipient_type",  # internal | external
    "kind",  # invitation | update | cancellation
    "subject",
    "start_utc",
    "recurring",  # yes | no
    "calendar",
    "event_id",
]

NO_DOMAIN = "(no domain)"

# Days one step of a Graph recurrence pattern can span, rounded up.
_PERIOD_DAYS = {
    "daily": 1,
    "weekly": 7,
    "absoluteMonthly": 31,
    "relativeMonthly": 31,
    "absoluteYearly": 366,
    "relativeYearly": 366,
}
# A series' endDate is a calendar day in the event's own time zone.
_DAY_SLACK = timedelta(days=1, hours=12)


@dataclass(frozen=True)
class Recipient:
    source: str  # the attendee's address on the source event
    dest: str  # the address the job would send to (a mapped account's dest_id)
    external: bool


def _domain(address: str) -> str:
    """The part after the last "@", lower-cased; "" for a name that has none
    (an object id used as `dest_id`, an X.500 address on an old event)."""
    _, at, domain = address.strip().rpartition("@")
    return domain.lower() if at else ""


def internal_domains(config: Config, extra: Iterable[str] = ()) -> frozenset[str]:
    """The mail domains that count as the organisation's own.

    Whatif never contacts the destination, so the tenant's verified domains
    cannot be read: the set is every domain a mapping names on either side
    (`source_id`, `previous_source_id`, `dest_id`), the Google admin's, and
    `extra` ("example.com" or "@example.com") for the ones the mappings do not
    show, such as an alias domain. Matching is exact: a subdomain is another
    domain."""
    names: list[str] = []
    for user in config.users:
        names += [user.source_id, user.dest_id, user.previous_source_id or ""]
    if isinstance(config.source, GoogleWorkspaceSourceConfig):
        names.append(config.source.admin_email)
    domains = {_domain(name) for name in names}
    domains.update(item.strip().lower().rpartition("@")[2] for item in extra)
    domains.discard("")
    return frozenset(domains)


def as_utc(moment: datetime) -> datetime:
    """`moment` in UTC; one without an offset is taken to be UTC already."""
    return (moment if moment.tzinfo else moment.replace(tzinfo=UTC)).astimezone(UTC)


def _zone(name: object) -> tzinfo:
    if isinstance(name, str) and name and name.upper() != "UTC":
        try:
            return ZoneInfo(name)
        except (KeyError, ValueError, OSError):
            pass  # a Windows zone name, or no zone database here: UTC is within a day
    return UTC


def _moment(value: object) -> datetime | None:
    """A Graph dateTimeTimeZone, or a bare ISO date / date-time, in UTC."""
    zone: object = None
    text = value
    if isinstance(value, dict):
        text, zone = value.get("dateTime"), value.get("timeZone")
    if not isinstance(text, str) or not text:
        return None
    try:
        moment = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        return None
    if moment.tzinfo is None:
        moment = moment.replace(tzinfo=_zone(zone))
    return moment.astimezone(UTC)


def _last_start(body: dict[str, Any], first: datetime | None) -> datetime | None:
    """The latest an occurrence of this event can start: `first` for a single
    event, None for a series with no end (or one whose end cannot be read).
    A series that ends after a number of occurrences gets an upper bound."""
    recurrence = body.get("recurrence")
    if not isinstance(recurrence, dict) or first is None:
        return first
    range_ = recurrence.get("range")
    pattern = recurrence.get("pattern")
    range_ = range_ if isinstance(range_, dict) else {}
    pattern = pattern if isinstance(pattern, dict) else {}
    try:
        if range_.get("type") == "endDate":
            end = date.fromisoformat(str(range_.get("endDate"))[:10])
            return datetime(end.year, end.month, end.day, tzinfo=UTC) + _DAY_SLACK
        if range_.get("type") == "numbered":
            count, interval = int(range_["numberOfOccurrences"]), int(pattern.get("interval") or 1)
            weekly = pattern.get("type") == "weekly"
            per_step = max(len(pattern.get("daysOfWeek") or []), 1) if weekly else 1
            steps = -(-max(count, 1) // per_step)  # rounded up
            days = _PERIOD_DAYS.get(str(pattern.get("type")), 366) * max(interval, 1) * steps
            return first + timedelta(days=days)
    except (KeyError, TypeError, ValueError, OverflowError):
        pass
    return None


def _cell(value: str) -> str:
    """A CSV cell a spreadsheet will not run as a formula: subjects and
    calendar names are text other people wrote."""
    return "'" + value if value[:1] in ("=", "+", "-", "@", "\t", "\r") else value


@dataclass
class InviteCounts:
    events: int = 0  # events that would mail at least one address
    emails: int = 0  # one per recipient of each of those events
    external: int = 0  # ...of which to an address outside the organisation

    @property
    def internal(self) -> int:
        return self.emails - self.external

    def add(self, emails: int, external: int, events: int = 1) -> None:
        self.events += events
        self.emails += emails
        self.external += external

    def merge(self, other: InviteCounts) -> None:
        self.add(other.emails, other.external, other.events)


@dataclass
class _Found:
    """What one user's calendars held; merged into the report in one step."""

    events_read: int = 0
    calendars_skipped: int = 0
    counted: InviteCounts = field(default_factory=InviteCounts)
    everything: InviteCounts = field(default_factory=InviteCounts)
    by_kind: dict[str, InviteCounts] = field(
        default_factory=lambda: {kind: InviteCounts() for kind in KINDS}
    )
    left_out: Counter[str] = field(default_factory=Counter)
    external_domains: Counter[str] = field(default_factory=Counter)
    rows: list[dict[str, str]] = field(default_factory=list)


class InviteReport:
    """Thread-safe tally of the invitation mail migrated calendars would cause.

    Hand `collect` to `Orchestrator.run_workload(..., mode="whatif")` (or call
    `Orchestrator.whatif_invites`, which does). With `detail` set, every email
    that is counted is also a row of that CSV, written user by user so one
    sender's rows stay together; the file holds real subjects and addresses,
    so keep its name under a gitignored pattern (`*_manifest.csv`).

    `after` is the moment "upcoming" is measured from (default: now);
    `all_events` drops both conditions and counts whatever the calendar job
    would create.
    """

    def __init__(
        self,
        config: Config,
        extra_internal_domains: Iterable[str] = (),
        detail: Path | None = None,
        *,
        all_events: bool = False,
        after: datetime | None = None,
    ) -> None:
        self.internal_domains = internal_domains(config, extra_internal_domains)
        self.detail = detail
        self.all_events = all_events
        self.after = as_utc(after) if after is not None else datetime.now(UTC)
        self.events_read = 0  # every event listed, with or without attendees
        self.calendars_skipped = 0  # other people's calendars: not migrated, not read
        self.failed_users = 0  # users whose calendars could not be read to the end
        self.by_kind: dict[str, InviteCounts] = {kind: InviteCounts() for kind in KINDS}
        self.by_user: dict[str, InviteCounts] = {}
        self.senders: dict[str, str] = {}  # source_id -> the mailbox that would send
        # Every event the calendar job would mail for, whatever was asked to be counted.
        self.everything = InviteCounts()
        self.left_out: Counter[str] = Counter()  # reason -> events not counted
        self.external_domains: Counter[str] = Counter()
        self._identities = IdentityMap(config.users)
        self._lock = threading.Lock()
        self._fh: IO[str] | None = None
        self._writer: csv.DictWriter[str] | None = None
        if detail is not None:
            self._fh = open(detail, "w", newline="", encoding="utf-8")
            self._writer = csv.DictWriter(self._fh, fieldnames=CSV_COLUMNS)
            self._writer.writeheader()
            self._fh.flush()

    @property
    def total(self) -> InviteCounts:
        """Every kind together."""
        total = InviteCounts()
        for counts in self.by_kind.values():
            total.merge(counts)
        return total

    def recipients(self, body: dict[str, Any], user: UserMapping) -> list[Recipient]:
        """Who is mailed when an event with this Graph body is written to
        `user`'s mailbox: its attendees, each once, without the mailbox owner,
        who becomes the organizer and is not invited. `dest` is the address the
        job would send to (a source identity rewritten to its destination).

        Internal means a mapped account or an address in one of
        `internal_domains`; everything else is external."""
        owner = {
            name.lower() for name in (user.source_id, user.dest_id, user.previous_source_id) if name
        }
        found: list[Recipient] = []
        seen: set[str] = set()
        for attendee in body.get("attendees") or []:
            holder = attendee.get("emailAddress") if isinstance(attendee, dict) else None
            address = holder.get("address") if isinstance(holder, dict) else None
            if not isinstance(address, str) or not address.strip():
                continue
            address = address.strip()
            mapped = self._identities.map_address(address) or address
            key = mapped.lower()
            if key in seen or key in owner or address.lower() in owner:
                continue
            seen.add(key)
            internal = mapped != address or _domain(mapped) in self.internal_domains
            found.append(Recipient(source=address, dest=mapped, external=not internal))
        return found

    def collect(self, ctx: JobContext) -> None:
        """Job function: count what migrating `ctx.user`'s calendars would mail."""
        ctx.require_capability("calendar")
        found = _Found()
        try:
            for cal in ctx.source.list_calendars(ctx.user):
                if cal.shared:
                    found.calendars_skipped += 1  # someone else's: the job leaves it out
                    continue
                self._collect_calendar(ctx, cal, found)
        finally:
            # What was read before a listing failed is still part of the answer.
            self._merge(ctx.user, found)

    def _collect_calendar(self, ctx: JobContext, cal: CalendarRef, found: _Found) -> None:
        user = ctx.user
        # Events the job would create, by id: an exception is applied onto one.
        created: dict[str, tuple[SourceEvent, list[Recipient]]] = {}
        exceptions: list[SourceEvent] = []
        listing = ctx.source.iter_events(user, cal, None)
        for event in ctx.track(listing, f"calendar:{cal.cal_id}"):
            found.events_read += 1
            if event.master_source_id:
                # Applied once the pass is over, as the job does: the listing
                # does not put a series before its exceptions.
                exceptions.append(event)
            elif not event.is_cancelled:
                invited = self.recipients(event.graph_body, user)
                created[event.source_id] = (event, invited)
                first = _moment(event.graph_body.get("start"))
                self._add(
                    found, user, cal, event, INVITATION, invited, event.subject,
                    event.is_organizer, first, _last_start(event.graph_body, first),
                )
        for event in exceptions:
            series = created.get(event.master_source_id)
            if series is None or not event.original_start:
                continue  # the job cannot place it and fails the item: nothing is sent
            master, invited = series
            # A cancelled occurrence is a stub: it names no organizer, attendees
            # or subject of its own, so those are its series'.
            organizer = master.is_organizer if event.is_organizer is None else event.is_organizer
            original = _moment(event.original_start)
            if event.is_cancelled:
                self._add(
                    found, user, cal, event, CANCELLATION, invited, master.subject,
                    organizer, original, original,
                )
            else:
                moved_to = _moment(event.graph_body.get("start")) or original
                changed = self.recipients(event.graph_body, user)
                self._add(
                    found, user, cal, event, UPDATE, changed, event.subject,
                    organizer, moved_to, moved_to,
                )

    def _why_left_out(
        self, organizer: bool | None, first: datetime | None, last: datetime | None
    ) -> str | None:
        """The reason an event is not counted, or None when it is. `last` is
        the latest it (or an occurrence of it) can start; None is "no end"."""
        if self.all_events:
            return None
        if organizer is None:
            return ORGANIZER_UNKNOWN
        if not organizer:
            return NOT_ORGANIZER
        if first is None:
            return NO_START
        if last is not None and last < self.after:
            return PAST
        return None

    def _add(
        self,
        found: _Found,
        user: UserMapping,
        cal: CalendarRef,
        event: SourceEvent,
        kind: str,
        who: list[Recipient],
        subject: str,
        organizer: bool | None,
        first: datetime | None,
        last: datetime | None,
    ) -> None:
        if not who:
            return
        external = sum(1 for r in who if r.external)
        found.everything.add(len(who), external)
        reason = self._why_left_out(organizer, first, last)
        if reason is not None:
            found.left_out[reason] += 1
            return
        found.counted.add(len(who), external)
        found.by_kind[kind].add(len(who), external)
        found.external_domains.update(_domain(r.dest) or NO_DOMAIN for r in who if r.external)
        if self._writer is None:
            return
        shared = {
            "sender_source": user.source_id,
            "sender_dest": user.dest_id,
            "kind": kind,
            "subject": subject,
            "start_utc": first.strftime("%Y-%m-%d %H:%M") if first else "",
            "recurring": "yes" if isinstance(event.graph_body.get("recurrence"), dict) else "no",
            "calendar": cal.name,
            "event_id": event.source_id,
        }
        for r in who:
            found.rows.append({
                **shared,
                "recipient_source": r.source,
                "recipient_dest": r.dest,
                "recipient_type": "external" if r.external else "internal",
            })

    def _merge(self, user: UserMapping, found: _Found) -> None:
        with self._lock:
            self.events_read += found.events_read
            self.calendars_skipped += found.calendars_skipped
            self.senders[user.source_id] = user.dest_id
            self.by_user.setdefault(user.source_id, InviteCounts()).merge(found.counted)
            self.everything.merge(found.everything)
            for kind, counts in found.by_kind.items():
                self.by_kind[kind].merge(counts)
            self.left_out.update(found.left_out)
            self.external_domains.update(found.external_domains)
            if self._writer is not None and self._fh is not None and not self._fh.closed:
                for row in found.rows:
                    self._writer.writerow({name: _cell(value) for name, value in row.items()})
                self._fh.flush()

    def close(self) -> None:
        with self._lock:
            if self._fh is not None and not self._fh.closed:
                self._fh.close()

    def __enter__(self) -> InviteReport:
        return self

    def __exit__(self, *_: object) -> None:
        self.close()
