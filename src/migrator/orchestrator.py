from __future__ import annotations

import logging
from collections import Counter
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor, as_completed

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
from .microsoft.accounts import (
    MAILBOX_WORKLOADS,
    AccountNotReady,
    require_mailbox,
    resolve_account,
)
from .microsoft.graph_client import GraphClient
from .progress import RunProgress
from .ratelimit import PerUserRateLimiter, registry
from .state.accounts import adopt_earlier_state
from .state.db import StateConflict, init_db, session_scope
from .state.models import JobRun
from .workloads.cursors import NoDeltaCursor

log = logging.getLogger(__name__)

JobFn = Callable[[JobContext], None]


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
