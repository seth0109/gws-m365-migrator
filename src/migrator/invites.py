"""The mail a calendar pass would cause, counted from the source alone.

Graph cannot create a meeting quietly: an event created with attendees is
mailed to every one of them as an invitation, from the mailbox it was created
in (see TODO.md). `InviteReport.collect` is a whatif-mode job function that
reads the calendars and events the calendar job would read and counts, per
event, who would be mailed and whether that address is outside the
organisation. Nothing is written to either tenant.

What is counted is what `calendar_job` would do on a first full pass:

- an event that would be created with attendees is one **invitation** per
  attendee. Every copy counts: a meeting that sits in five migrated calendars
  is created five times, each time with that mailbox as its organizer.
- a changed occurrence of a recurring series is PATCHed onto the migrated
  series (an **update** to its attendees) and a deleted one is removed from it
  (a **cancellation** to the series' attendees). Exchange decides whether such
  a change is worth a notice, so these two are upper bounds.

The state database is not consulted: events an earlier pass already migrated
are counted too.
"""
from __future__ import annotations

import csv
import threading
from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path
from typing import IO, Any

from .config import Config, GoogleWorkspaceSourceConfig, UserMapping
from .connectors.base import SourceEvent
from .context import JobContext
from .transform.identities import IdentityMap

INVITATION = "invitation"  # an event created with attendees
UPDATE = "update"  # a changed occurrence, PATCHed onto its series
CANCELLATION = "cancellation"  # a deleted occurrence, removed from its series
KINDS = (INVITATION, UPDATE, CANCELLATION)

CSV_COLUMNS = [
    "source_user",
    "dest_user",
    "calendar",
    "source_id",
    "subject",
    "kind",
    "emails",
    "external",
    "internal_recipients",
    "external_recipients",
]

NO_DOMAIN = "(no domain)"

# (internal, external) addresses one event would mail.
Recipients = tuple[list[str], list[str]]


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


@dataclass
class InviteCounts:
    events: int = 0  # events that would mail at least one address
    emails: int = 0  # one per recipient of each of those events
    external: int = 0  # ...of which to an address outside the organisation

    @property
    def internal(self) -> int:
        return self.emails - self.external

    def add(self, emails: int, external: int) -> None:
        self.events += 1
        self.emails += emails
        self.external += external


class InviteReport:
    """Thread-safe tally of the mail a calendar pass would cause.

    Hand `collect` to `Orchestrator.run_workload(..., mode="whatif")` (or call
    `Orchestrator.whatif_invites`, which does). With `detail` set, every event
    that would mail someone is also written to that CSV as it is found, so a
    long inventory survives an interrupt; the file holds real subjects and
    addresses, so keep its name under a gitignored pattern (`*_manifest.csv`).
    """

    def __init__(
        self,
        config: Config,
        extra_internal_domains: Iterable[str] = (),
        detail: Path | None = None,
    ) -> None:
        self.internal_domains = internal_domains(config, extra_internal_domains)
        self.detail = detail
        self.events_read = 0  # every event listed, with or without attendees
        self.failed_users = 0  # users whose calendars could not be read to the end
        self.by_kind: dict[str, InviteCounts] = {kind: InviteCounts() for kind in KINDS}
        self.by_user: dict[str, InviteCounts] = {}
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
        kinds = self.by_kind.values()
        return InviteCounts(
            events=sum(c.events for c in kinds),
            emails=sum(c.emails for c in kinds),
            external=sum(c.external for c in kinds),
        )

    def recipients(self, body: dict[str, Any], user: UserMapping) -> Recipients:
        """Who is mailed when an event with this Graph body is written to
        `user`'s mailbox: its attendees, at the addresses the job would send
        (source identities rewritten to their destination), each once, without
        the mailbox owner, who becomes the organizer and is not invited.

        Internal means a mapped account or an address in one of
        `internal_domains`; everything else is external."""
        owner = {
            name.lower() for name in (user.source_id, user.dest_id, user.previous_source_id) if name
        }
        internal: list[str] = []
        external: list[str] = []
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
            if mapped != address or _domain(mapped) in self.internal_domains:
                internal.append(mapped)
            else:
                external.append(mapped)
        return internal, external

    def collect(self, ctx: JobContext) -> None:
        """Job function: count what migrating `ctx.user`'s calendars would mail."""
        ctx.require_capability("calendar")
        user = ctx.user
        with self._lock:
            self.by_user.setdefault(user.source_id, InviteCounts())
        for cal in ctx.source.list_calendars(user):
            created: dict[str, Recipients] = {}  # event the job would create -> its invitees
            exceptions: list[SourceEvent] = []
            listing = ctx.source.iter_events(user, cal, None)
            for event in ctx.track(listing, f"calendar:{cal.cal_id}"):
                with self._lock:
                    self.events_read += 1
                if event.master_source_id:
                    # Applied onto the series once the pass is over, as the job
                    # does: the listing does not put a series before its exceptions.
                    exceptions.append(event)
                elif not event.is_cancelled:
                    created[event.source_id] = invited = self.recipients(event.graph_body, user)
                    self._add(user, cal.name, event, INVITATION, invited)
            for event in exceptions:
                series = created.get(event.master_source_id)
                if series is None or not event.original_start:
                    continue  # the job cannot place it and fails the item: nothing is sent
                if event.is_cancelled:
                    self._add(user, cal.name, event, CANCELLATION, series)
                else:
                    changed = self.recipients(event.graph_body, user)
                    self._add(user, cal.name, event, UPDATE, changed)

    def _add(
        self, user: UserMapping, calendar: str, event: SourceEvent, kind: str, who: Recipients
    ) -> None:
        internal, external = who
        emails = len(internal) + len(external)
        if not emails:
            return
        with self._lock:
            self.by_kind[kind].add(emails, len(external))
            self.by_user.setdefault(user.source_id, InviteCounts()).add(emails, len(external))
            self.external_domains.update(_domain(a) or NO_DOMAIN for a in external)
            if self._writer is not None and self._fh is not None:
                self._writer.writerow({
                    "source_user": user.source_id,
                    "dest_user": user.dest_id,
                    "calendar": calendar,
                    "source_id": event.source_id,
                    "subject": event.subject,
                    "kind": kind,
                    "emails": emails,
                    "external": len(external),
                    "internal_recipients": "; ".join(internal),
                    "external_recipients": "; ".join(external),
                })
                self._fh.flush()

    def close(self) -> None:
        with self._lock:
            if self._fh is not None and not self._fh.closed:
                self._fh.close()

    def __enter__(self) -> InviteReport:
        return self

    def __exit__(self, *_: object) -> None:
        self.close()
