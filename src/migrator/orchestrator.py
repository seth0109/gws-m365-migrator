from __future__ import annotations

import logging
from collections import Counter
from collections.abc import Callable, Iterable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import migrator as _pkg

from .auth.ms_auth import MSTokenProvider
from .config import (
    Config,
    GoogleWorkspaceSourceConfig,
    Microsoft365SourceConfig,
    UserMapping,
)
from .connectors.base import BaseSource
from .connectors.factory import build_source
from .context import JobContext
from .invites import InviteReport
from .microsoft.accounts import (
    MAILBOX_WORKLOADS,
    AccountNotReady,
    require_mailbox,
    resolve_account,
)
from .microsoft.graph_client import GraphClient
from .microsoft.onedrive import (
    OneDriveRequestRefused,
    onedrive_exists,
    request_onedrives,
    wait_for_onedrives,
)
from .progress import RunProgress
from .ratelimit import PerUserRateLimiter, registry
from .state.accounts import adopt_earlier_state
from .state.db import StateConflict, has_state, init_db, session_scope
from .state.models import JobRun
from .workloads.cursors import NoDeltaCursor

log = logging.getLogger(__name__)

JobFn = Callable[[JobContext], None]


@dataclass
class AccountsRecorded:
    """What `Orchestrator.record_accounts` found, for the CLI to report."""

    total: int
    failed: int = 0  # an account that did not resolve, or state that could not be joined
    with_source_id: int = 0  # mappings whose source account has a directory id
    # Recorded, but nothing has been migrated under this source_id: an account
    # not migrated yet — or, after a rename, one not tied to its earlier name.
    without_state: list[str] = field(default_factory=list)


@dataclass
class OneDrivesProvisioned:
    """What `Orchestrator.provision_onedrives` found and did, for the CLI to report."""

    existing: int = 0  # accounts that already had a OneDrive
    requested: int = 0  # accounts SharePoint was asked to create one for
    shared: int = 0  # shared-mailbox mappings: there is no OneDrive to create
    failed: int = 0  # destination accounts that did not resolve
    refused: str | None = None  # why SharePoint did not take the request
    # Sign-in names of the accounts that had no OneDrive when the method returned.
    missing: list[str] = field(default_factory=list)


class Orchestrator:
    def __init__(self, config: Config) -> None:
        self.config = config
        _pkg._current_config = config
        init_db(config.state_db)
        self._setup_rate_limiters()
        # Token providers are built lazily so whatif (inventory-only) runs do not
        # require valid Microsoft credentials or a readable certificate.
        self._dest_token_provider: MSTokenProvider | None = None
        self._source_token_provider: MSTokenProvider | None = None
        self._per_user_limiter = PerUserRateLimiter(
            rate=config.rate_limits.graph_requests_per_mailbox_per_minute / 60.0
        )

    def _setup_rate_limiters(self) -> None:
        rl = self.config.rate_limits
        registry.register("google_global", rl.google_requests_per_second)
        registry.register("graph_global", rl.graph_requests_per_second)

    # -- destination Graph -------------------------------------------------- #
    def _get_dest_token_provider(self) -> MSTokenProvider:
        if self._dest_token_provider is None:
            self._dest_token_provider = MSTokenProvider.from_config(self.config.destination)
        return self._dest_token_provider

    def dest_graph_client(self) -> GraphClient:
        # The client takes its Graph service root from the token provider, so
        # each tenant is called on its own cloud (e.g. commercial → GCC High).
        return GraphClient(
            token_provider=self._get_dest_token_provider(),
            per_user_limiter=self._per_user_limiter,
        )

    # -- source Graph (microsoft365 source only) ---------------------------- #
    def _get_source_token_provider(self) -> MSTokenProvider:
        if self._source_token_provider is None:
            s = self.config.source
            assert isinstance(s, Microsoft365SourceConfig)
            self._source_token_provider = MSTokenProvider.from_config(s)
        return self._source_token_provider

    def source_graph_client(self) -> GraphClient:
        s = self.config.source
        assert isinstance(s, Microsoft365SourceConfig)
        return GraphClient(
            token_provider=self._get_source_token_provider(),
            per_user_limiter=self._per_user_limiter,
            # Source message/contact/event ids are the state DB's keys for
            # "already migrated": they must not change when the user files an
            # item into another folder between two passes.
            immutable_ids=s.immutable_ids,
        )

    def _build_source(self) -> BaseSource:
        factory = (
            self.source_graph_client
            if isinstance(self.config.source, Microsoft365SourceConfig)
            else None
        )
        return build_source(self.config, source_graph_client_factory=factory)

    def run_shared_drives(self, mode: str = "full") -> None:
        """Migrate configured Google Shared Drives → SharePoint (tenant-level).

        `mode="delta"` reads the per-drive sync cursor stored by the previous run
        and migrates only changed files."""
        from .workloads.files_job import run_shared_drives as job

        src_cfg = self.config.source
        if not isinstance(src_cfg, GoogleWorkspaceSourceConfig):
            raise RuntimeError("shared-drives migration requires a google_workspace source")
        if not self.config.shared_drives:
            log.warning("No shared_drives configured — nothing to do")
            return
        # Enumerate/download Drive content by impersonating the Workspace admin.
        impersonation = UserMapping(source_id=src_cfg.admin_email, dest_id="")
        with self._build_source() as source, self.dest_graph_client() as gc:
            ctx = JobContext(
                user=impersonation, source=source, dest_gc=gc, mode=mode, config=self.config
            )
            job(ctx)

    def run_sharepoint_sites(self, mode: str = "full") -> None:
        """Migrate configured SharePoint sites between M365 tenants (tenant-level).

        `mode="delta"` reads the per-site sync cursor stored by the previous run
        and migrates only changed files."""
        from .workloads.files_job import run_sharepoint_sites as job

        if not isinstance(self.config.source, Microsoft365SourceConfig):
            raise RuntimeError("sharepoint site migration requires a microsoft365 source")
        if not self.config.sharepoint_sites:
            log.warning("No sharepoint_sites configured — nothing to do")
            return
        # State for site libraries is namespaced by source site id, not a user.
        sentinel = UserMapping(source_id="__sharepoint__", dest_id="")
        with self._build_source() as source, self.dest_graph_client() as gc:
            ctx = JobContext(
                user=sentinel, source=source, dest_gc=gc, mode=mode, config=self.config
            )
            job(ctx)

    def run_workload(
        self,
        workload_name: str,
        job_fn: JobFn,
        mode: str = "full",
        max_workers: int = 4,
        users: list[UserMapping] | None = None,
    ) -> int:
        """Run one workload across users; returns the number of users whose run
        failed outright (item-level failures live in ItemMap)."""
        # None = every configured user; an explicit (even empty) list is honoured
        # as-is so a caller's filter can never widen into a whole-tenant run.
        target_users = self.config.users if users is None else users
        log.info("Starting workload=%s mode=%s users=%d", workload_name, mode, len(target_users))

        failed = 0
        not_ready: Counter[str] = Counter()  # what to fix -> users it applies to
        with (
            RunProgress(workload_name, len(target_users)) as display,
            ThreadPoolExecutor(max_workers=max_workers) as pool,
        ):
            futures = {
                pool.submit(self._run_user, workload_name, job_fn, user, mode, display): user
                for user in target_users
            }
            for future in as_completed(futures):
                user = futures[future]
                try:
                    items = future.result()
                    log.info(
                        "Completed %s for %s (%s item(s) processed)",
                        workload_name, user.source_id, f"{items:,}",
                    )
                except NoDeltaCursor as exc:
                    # An operator instruction, not a crash: one line, and it
                    # still counts as a failed run so the CLI exits 1.
                    failed += 1
                    log.error("Skipped %s delta: %s", workload_name, exc)
                except StateConflict as exc:
                    # previous_source_id names a migration that cannot be joined
                    # to this one: for the operator to settle, user by user.
                    failed += 1
                    log.error("Skipped %s for %s: %s", workload_name, user.source_id, exc)
                except AccountNotReady as exc:
                    # A mapping that names an account its tenant does not have
                    # (yet) is for the operator to fix: one line per user, and
                    # the explanation once, after the run.
                    failed += 1
                    not_ready[exc.remedy] += 1
                    log.error(
                        "Skipped %s for %s — %s: %s",
                        workload_name, user.source_id, exc.side, exc.brief,
                    )
                except Exception:
                    failed += 1
                    log.exception("Failed %s for %s", workload_name, user.source_id)
                finally:
                    display.user_finished()
        for remedy, count in not_ready.items():
            log.error(
                "%d of %d user(s) skipped for %s. %s",
                count, len(target_users), workload_name, remedy,
            )
        return failed

    def whatif_invites(
        self,
        users: list[UserMapping] | None = None,
        internal_domains: Iterable[str] = (),
        detail: Path | None = None,
        all_events: bool = False,
        after: datetime | None = None,
    ) -> InviteReport:
        """Count the invitation mail migrated calendars would cause: who would
        send it, to whom, and how many of those addresses are outside the
        organisation.

        By default only upcoming meetings the migrated user organises are
        counted (`after`: the moment "upcoming" is measured from, default now);
        `all_events` counts what the calendar job does today, which is every
        event it creates with attendees. See `invites.py`.

        A whatif run of the calendar listing with `InviteReport.collect` in
        place of the calendar job, so only the source is read and nothing is
        sent; it runs whether or not `workloads.calendar.enabled` is set, since
        deciding that is what the number is for. `internal_domains` adds to the
        domains the mappings name (see `invites.internal_domains`); `detail` is
        an optional CSV with one row per email. Users whose calendars could
        not be read are in `failed_users`: the counts are then a lower bound."""
        report = InviteReport(
            self.config, internal_domains, detail, all_events=all_events, after=after
        )
        with report:
            report.failed_users = self.run_workload(
                "calendar",
                report.collect,
                mode="whatif",
                max_workers=self.config.workloads.calendar.concurrency,
                users=users,
            )
        return report

    def record_accounts(self, users: list[UserMapping] | None = None) -> AccountsRecorded:
        """Resolve both accounts of each mapping and record their directory
        object ids: what a run does before a user's job, without the job.

        This is how the ids get recorded ahead of a domain cutover without
        waiting for a delta pass. Run again after the config was edited to the
        new names, it ties each renamed account to its earlier migration exactly
        as the next run would (`adopt_earlier_state`) and says which accounts
        are left with no state. It reads both tenants (`GET /users/{id}`) and
        writes nothing but the state database."""
        targets = self.config.users if users is None else users
        configured = {u.source_id for u in self.config.users}
        result = AccountsRecorded(total=len(targets))
        not_ready: Counter[str] = Counter()  # what to fix -> accounts it applies to
        with self._build_source() as source, self.dest_graph_client() as gc:
            for user in targets:
                try:
                    source.check_account(user)
                    dest_account = str(
                        resolve_account(
                            gc, user.dest_id, "dest_id", self.config.destination,
                            sample_names=False,
                        )["id"]
                    )
                    source_account = source.account_id(user)
                    adopt_earlier_state(user, configured, source_account, dest_account)
                except AccountNotReady as exc:
                    result.failed += 1
                    not_ready[exc.remedy] += 1
                    log.error("Not recorded: %s — %s: %s", user.source_id, exc.side, exc.brief)
                    continue
                except StateConflict as exc:
                    result.failed += 1
                    log.error("Not recorded: %s: %s", user.source_id, exc)
                    continue
                if source_account:
                    result.with_source_id += 1
                with session_scope() as session:
                    if not has_state(session, user.source_id):
                        result.without_state.append(user.source_id)
                log.info(
                    "Recorded %s → %s (source account %s, destination account %s)",
                    user.source_id, user.dest_id,
                    source_account or "has no directory id", dest_account,
                )
        for remedy, count in not_ready.items():
            log.error("%d of %d account(s) not recorded. %s", count, len(targets), remedy)
        return result

    def provision_onedrives(
        self,
        users: list[UserMapping] | None = None,
        wait_seconds: float = 600,
        poll_seconds: float = 30,
    ) -> OneDrivesProvisioned:
        """Ask SharePoint to create the OneDrive of every destination account
        that has none, then wait up to `wait_seconds` for them to come online.

        The files job does this for one account at a time, each worker waiting
        for its own drive. Here every account that lacks one goes out in a
        single request ahead of the run, so the drives are there when it starts.
        Only the destination tenant is contacted; shared mailboxes have no
        OneDrive and are skipped; nothing is recorded in the state database, so
        running it again is how to see which drives are still missing (the ones
        that are get requested again, which SharePoint accepts)."""
        targets = self.config.users if users is None else users
        dest = self.config.destination
        result = OneDrivesProvisioned()
        not_ready: Counter[str] = Counter()  # what to fix -> accounts it applies to
        checked: set[str] = set()
        missing: dict[str, str] = {}  # object id -> sign-in name, which the request takes
        with self.dest_graph_client() as gc:
            for user in targets:
                if user.mailbox_type == "shared":
                    result.shared += 1
                    continue
                try:
                    account = resolve_account(
                        gc, user.dest_id, "dest_id", dest, sample_names=False
                    )
                except AccountNotReady as exc:
                    result.failed += 1
                    not_ready[exc.remedy] += 1
                    log.error("No OneDrive requested — %s: %s", exc.side, exc.brief)
                    continue
                account_id = str(account["id"])
                if account_id in checked:  # two mappings into one account
                    continue
                checked.add(account_id)
                if onedrive_exists(gc, account_id):
                    result.existing += 1
                else:
                    missing[account_id] = str(account.get("userPrincipalName") or user.dest_id)
            for remedy, count in not_ready.items():
                log.error("%d of %d account(s) not found. %s", count, len(targets), remedy)
            if not missing:
                return result
            try:
                host = request_onedrives(gc, list(missing.values()))
            except OneDriveRequestRefused as exc:
                result.refused = str(exc).rstrip(".")
                result.missing = sorted(missing.values())
                return result
            result.requested = len(missing)
            log.info("Asked %s to create the OneDrive of %d account(s)", host, len(missing))
            wait_for_onedrives(gc, missing, wait_seconds, poll_seconds)
            result.missing = sorted(missing.values())
            if wait_seconds > 0:
                for name in result.missing:
                    log.warning("Still no OneDrive for %s", name)
        return result

    def _check_destination(self, gc: GraphClient, user: UserMapping, workload_name: str) -> str:
        """Raise AccountNotReady unless `user.dest_id` can take this workload;
        returns the account's directory object id."""
        dest = self.config.destination
        account = resolve_account(gc, user.dest_id, "dest_id", dest, sample_names=False)
        account_id = str(account["id"])
        if workload_name in MAILBOX_WORKLOADS:
            require_mailbox(gc, account_id, user.dest_id, dest)
        return account_id

    def _run_user(
        self,
        workload_name: str,
        job_fn: JobFn,
        user: UserMapping,
        mode: str,
        display: RunProgress,
    ) -> int:
        """Run one user's job; returns how many source items it went through
        (migrated, already migrated, or failed)."""
        with session_scope() as session:
            run = JobRun(
                user_email=user.source_id,
                workload=workload_name,
                mode=mode,
                status="running",
            )
            session.add(run)
            session.flush()
            run_id = run.id

        try:
            # The user's row is on screen for as long as the job runs.
            with display.user(user.source_id) as progress, self._build_source() as source:
                # Both ends of the mapping are checked before any work is done.
                source.check_account(user)
                if mode == "whatif":
                    # Inventory-only: never touch the destination. Jobs read from
                    # the source and write rows to the package-level ManifestWriter.
                    ctx = JobContext(
                        user=user, source=source, dest_gc=None, mode=mode,
                        config=self.config, progress=progress,
                    )
                    job_fn(ctx)
                else:
                    with self.dest_graph_client() as client:
                        dest_account = self._check_destination(client, user, workload_name)
                        # An account renamed since the earlier passes (a domain
                        # cutover) carries on from their state, not from nothing.
                        adopt_earlier_state(
                            user,
                            {u.source_id for u in self.config.users},
                            source.account_id(user),
                            dest_account,
                        )
                        ctx = JobContext(
                            user=user, source=source, dest_gc=client, mode=mode,
                            config=self.config, progress=progress,
                        )
                        job_fn(ctx)
            with session_scope() as session:
                done = session.get(JobRun, run_id)
                if done:
                    done.status = "done"
            return progress.completed
        except Exception as exc:
            with session_scope() as session:
                failed = session.get(JobRun, run_id)
                if failed:
                    failed.status = "failed"
                    failed.error_count += 1
            raise exc
