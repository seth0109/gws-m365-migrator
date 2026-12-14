from __future__ import annotations

import logging
from datetime import UTC, datetime
from pathlib import Path
from typing import Annotated

import httpx
import typer
from rich.console import Console
from rich.logging import RichHandler

from .config import Config, UserMapping, load_config
from .connectors.factory import source_capabilities
from .invites import InviteCounts, InviteReport
from .microsoft.accounts import AccountNotReady, resolve_account
from .microsoft.graph_client import GraphClient
from .orchestrator import JobFn, Orchestrator
from .state.db import (
    count_failed_items_since,
    count_items_kept_elsewhere,
    count_items_left_incomplete,
    session_scope,
)

app = typer.Typer(help="Multi-source → Microsoft 365 migration tool", no_args_is_help=True)
console = Console()

_CONFIG_OPT = typer.Option("--config", "-c", help="Path to YAML config file")
_USER_OPT = typer.Option("--user", "-u", help="Limit run to a single source identity")

# Order workloads run in run-all / delta / whatif.
_WORKLOAD_ORDER = ("contacts", "calendar", "files", "mail")


def _setup_logging(level: str, log_file: Path | None) -> None:
    handlers: list[logging.Handler] = [RichHandler(rich_tracebacks=True)]
    if log_file:
        # utf-8 so unicode in log messages (e.g. the "→" arrow) doesn't crash the
        # handler on Windows, where FileHandler otherwise defaults to cp1252.
        handlers.append(logging.FileHandler(log_file, encoding="utf-8"))
    logging.basicConfig(level=level, handlers=handlers, format="%(message)s", datefmt="[%X]")


def _load_config(config_path: Path) -> Config:
    """`load_config`, with a file that cannot be opened reported in one line: it
    is a slip (another folder, another file name), not a crash to dump a stack for."""
    try:
        return load_config(config_path)
    except OSError as exc:
        from rich.markup import escape

        console.print(
            f"[red]Cannot read the config file {escape(str(config_path.resolve()))}: "
            f"{escape(exc.strerror or str(exc))}. Nothing was run. A relative --config, and "
            "the relative paths inside the config (state_db, the key files, the log), are "
            f"looked up from the working directory, which is {escape(str(Path.cwd()))}: run "
            "the command from the folder the earlier runs used, so that it finds their "
            "state database."
        )
        raise typer.Exit(1) from None


def _build_orchestrator(config_path: Path) -> Orchestrator:
    cfg = _load_config(config_path)
    _setup_logging(cfg.log_level, cfg.log_file)
    return Orchestrator(cfg)


def _filter_users(cfg: Config, user: str | None) -> list[UserMapping] | None:
    """`--user` narrows the run to one mapping; None means every configured user.

    A `--user` that matches nothing is an error, never a fall-through to all
    users — a typo must not migrate the whole tenant."""
    if not user:
        return None
    matched = [u for u in cfg.users if u.source_id == user]
    if not matched:
        console.print(
            f"[red]--user {user!r} does not match any configured source_id; nothing run."
        )
        raise typer.Exit(1)
    return matched


def _require_capability(cfg: Config, workload: str) -> None:
    caps = source_capabilities(cfg)
    if workload not in caps:
        console.print(
            f"[red]Source '{cfg.source.type}' does not support the '{workload}' workload "
            f"(supports: {', '.join(sorted(caps))})."
        )
        raise typer.Exit(1)


def _job_fn(workload: str) -> JobFn:
    from .workloads.calendar_job import run_calendar
    from .workloads.contacts_job import run_contacts
    from .workloads.files_job import run_files
    from .workloads.mail_job import run_mail

    fns: dict[str, JobFn] = {
        "contacts": run_contacts,
        "calendar": run_calendar,
        "files": run_files,
        "mail": run_mail,
    }
    return fns[workload]


def _utc_now_naive() -> datetime:
    # ItemMap.updated_at stores SQLite CURRENT_TIMESTAMP (naive UTC).
    return datetime.now(UTC).replace(tzinfo=None)


def _exit_if_failures(failed_users: int, since: datetime) -> None:
    """Exit 1 when the run left anything behind — a failed user-level run or
    failed items — so scripted cutovers can't mistake a bad run for success."""
    with session_scope() as s:
        failed_items = count_failed_items_since(s, since)
        outstanding = count_failed_items_since(s, datetime(1970, 1, 1))
        incomplete = count_items_left_incomplete(s)
        elsewhere = count_items_kept_elsewhere(s)
    if incomplete:
        # Not a failure (the messages are migrated, and it is the configured
        # answer to what the cloud cannot take), but not nothing either.
        console.print(
            f"[yellow]{incomplete} migrated message(s) are missing an attachment over "
            "3 MB, which the destination cloud cannot take (all users, all runs). Each "
            "has a text file in its place; `migrator validate` lists them. With "
            "workloads.mail.oversize_attachments: onedrive, a pass that lists those "
            "messages saves the attachments to the owner's OneDrive."
        )
    if elsewhere:
        console.print(
            f"{elsewhere} migrated message(s) have their attachment(s) over 3 MB in the "
            "owner's OneDrive, under 'Migrated mail attachments', instead of in the "
            "message (all users, all runs).",
            highlight=False,
        )
    if failed_users or failed_items:
        console.print(
            f"[red]Run finished with failures: {failed_users} user run(s), "
            f"{failed_items} item(s). State is kept — re-run to retry."
        )
        raise typer.Exit(1)
    if outstanding:
        # A delta retries a failed item only if it lists it again. One that
        # lists everything does (Microsoft 365 mail with replay_read_state); the
        # rest list what changed since the cursor, and an item that failed in an
        # earlier pass sits behind it. Say so rather than let exit 0 imply "all done".
        console.print(
            f"[yellow]{outstanding} item(s) from earlier runs are still marked failed "
            "(all users). A delta retries only the ones it lists again — re-run the "
            "full workload command for those users; `migrator validate` shows where "
            "they are."
        )


def _run_single(workload: str, config: Path, user: str | None, mode: str = "full") -> None:
    orch = _build_orchestrator(config)
    _require_capability(orch.config, workload)
    started = _utc_now_naive()
    failed_users = orch.run_workload(
        workload,
        _job_fn(workload),
        mode=mode,
        max_workers=getattr(orch.config.workloads, workload).concurrency,
        users=_filter_users(orch.config, user),
    )
    _exit_if_failures(failed_users, started)


@app.command()
def contacts(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Migrate contacts to Outlook."""
    _run_single("contacts", config, user)


@app.command()
def calendar(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Migrate calendars and events."""
    _run_single("calendar", config, user)


@app.command()
def files(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Migrate personal files to OneDrive."""
    _run_single("files", config, user)


@app.command()
def mail(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Migrate mail to Outlook (Gmail / IMAP / Microsoft 365 source)."""
    _run_single("mail", config, user)


@app.command("shared-drives")
def shared_drives(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    delta: Annotated[
        bool, typer.Option("--delta", help="Migrate only files changed since the last run.")
    ] = False,
) -> None:
    """Migrate Google Shared Drives → SharePoint (auto-provisions a site per drive)."""
    orch = _build_orchestrator(config)
    if orch.config.source.type != "google_workspace":
        console.print("[red]shared-drives is only available for a google_workspace source.")
        raise typer.Exit(1)
    started = _utc_now_naive()
    orch.run_shared_drives(mode="delta" if delta else "full")
    _exit_if_failures(0, started)


@app.command()
def sharepoint(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    delta: Annotated[
        bool, typer.Option("--delta", help="Migrate only files changed since the last run.")
    ] = False,
) -> None:
    """Migrate SharePoint sites between Microsoft 365 tenants (microsoft365 source)."""
    orch = _build_orchestrator(config)
    if orch.config.source.type != "microsoft365":
        console.print("[red]sharepoint is only available for a microsoft365 source.")
        raise typer.Exit(1)
    started = _utc_now_naive()
    orch.run_sharepoint_sites(mode="delta" if delta else "full")
    _exit_if_failures(0, started)


@app.command("run-all")
def run_all(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Run all enabled + supported workloads in sequence."""
    orch = _build_orchestrator(config)
    cfg = orch.config
    caps = source_capabilities(cfg)
    users = _filter_users(cfg, user)
    started = _utc_now_naive()
    failed_users = 0
    for workload in _WORKLOAD_ORDER:
        wcfg = getattr(cfg.workloads, workload)
        if not wcfg.enabled:
            continue
        if workload not in caps:
            console.print(
                f"[yellow]Skipping '{workload}' — unsupported by source '{cfg.source.type}'."
            )
            continue
        failed_users += orch.run_workload(
            workload, _job_fn(workload), max_workers=wcfg.concurrency, users=users
        )
    _exit_if_failures(failed_users, started)


@app.command()
def delta(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Run a delta pass using stored sync cursors (post-cutover sync)."""
    orch = _build_orchestrator(config)
    cfg = orch.config
    caps = source_capabilities(cfg)
    users = _filter_users(cfg, user)
    started = _utc_now_naive()
    failed_users = 0
    for workload in _WORKLOAD_ORDER:
        wcfg = getattr(cfg.workloads, workload)
        if not wcfg.enabled or workload not in caps:
            continue
        failed_users += orch.run_workload(
            workload, _job_fn(workload), mode="delta", max_workers=wcfg.concurrency, users=users
        )
    _exit_if_failures(failed_users, started)


@app.command()
def whatif(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
    output: Annotated[
        Path, typer.Option("--output", "-o", help="CSV output path")
    ] = Path("whatif_manifest.csv"),
) -> None:
    """Dry-run inventory: enumerate every item that would be moved and write a CSV.

    Does not connect to the destination or modify state.
    """
    import migrator as _pkg

    from .whatif import ManifestWriter

    orch = _build_orchestrator(config)
    cfg = orch.config
    caps = source_capabilities(cfg)
    users = _filter_users(cfg, user)

    with ManifestWriter(output) as manifest:
        _pkg._current_manifest = manifest
        try:
            for workload in _WORKLOAD_ORDER:
                wcfg = getattr(cfg.workloads, workload)
                if not wcfg.enabled or workload not in caps:
                    continue
                orch.run_workload(
                    workload, _job_fn(workload), mode="whatif",
                    max_workers=wcfg.concurrency, users=users,
                )
        finally:
            count = manifest.count
            _pkg._current_manifest = None

    console.print(f"[green]Whatif manifest written: {output} ({count} items)")


@app.command("whatif-invites")
def whatif_invites(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
    output: Annotated[
        Path,
        typer.Option(
            "--output", "-o",
            help="CSV with one row per email: who would send it, to whom, for which event",
        ),
    ] = Path("invites_manifest.csv"),
    internal_domain: Annotated[
        list[str] | None,
        typer.Option(
            "--internal-domain", "-d",
            help="A mail domain of your own that no mapping shows, e.g. an alias domain "
            "(repeatable). Addresses in any other domain count as external.",
        ),
    ] = None,
    after: Annotated[
        datetime | None,
        typer.Option(
            "--after",
            formats=["%Y-%m-%d", "%Y-%m-%dT%H:%M", "%Y-%m-%dT%H:%M:%S"],
            help="Count meetings from this moment (UTC) instead of from now, for example "
            "the cutover date",
        ),
    ] = None,
    all_events: Annotated[
        bool,
        typer.Option(
            "--all-events",
            help="Count every event the calendar workload creates with attendees: past "
            "ones and ones other people organised as well",
        ),
    ] = False,
) -> None:
    """Dry run: count the invitation emails that upcoming meetings organised by
    the migrated users would send, and how many of them go to external addresses.

    Reads the source calendars only. Nothing is sent, the destination is not
    contacted, and it runs whether or not the calendar workload is enabled.
    """
    from rich.markup import escape

    orch = _build_orchestrator(config)
    cfg = orch.config
    _require_capability(cfg, "calendar")
    report = orch.whatif_invites(
        _filter_users(cfg, user), internal_domain or (), output,
        all_events=all_events, after=after,
    )

    _print_invite_report(report, cfg.workloads.calendar.invitations)
    console.print(
        f"Saved to {escape(str(output))}: {report.total.emails:,} row(s), one per email, "
        "with the sender and the recipient both as the source names them and as the "
        "destination would.",
        highlight=False,
    )
    if report.failed_users:
        console.print(
            f"[red]The calendars of {report.failed_users} user(s) could not be read to the end "
            "(see the lines above), so the real numbers are higher than these."
        )
        raise typer.Exit(1)


def _print_invite_report(report: InviteReport, invitations: str) -> None:
    from rich import box
    from rich.markup import escape
    from rich.table import Table

    from .invites import CANCELLATION, INVITATION, REASONS, UPDATE

    def numbers(c: InviteCounts) -> tuple[str, str, str, str]:
        return f"{c.events:,}", f"{c.emails:,}", f"{c.internal:,}", f"{c.external:,}"

    def table(*first_columns: str) -> Table:
        t = Table(box=box.SIMPLE_HEAD)
        for name in first_columns:
            t.add_column(name)
        for name in ("Events", "Emails", "Internal", "External"):
            t.add_column(name, justify="right")
        return t

    sent = report.by_kind[INVITATION]
    subject = (
        "A calendar pass that invites everybody" if report.all_events
        else "Upcoming meetings that the migrated users organise"
    )
    console.print(
        f"[bold]{subject} would send {sent.emails:,} invitation email(s), "
        f"{sent.external:,} of them to external addresses.",
        highlight=False,
    )
    read = (
        f"{report.events_read:,} event(s) read in the calendars of {len(report.by_user)} "
        "user(s). One email is one attendee of one event."
    )
    if report.calendars_skipped:
        read += (
            f" {report.calendars_skipped:,} calendar(s) on their lists belong to someone "
            "else and were not read: the calendar workload does not migrate those."
        )
    every = (
        f"{report.everything.emails:,} email(s), {report.everything.external:,} of them external"
    )
    if report.all_events:
        console.print(
            f"{read} A meeting that is in several migrated calendars is created, and sent, "
            "once for each of them.",
            highlight=False,
        )
    else:
        console.print(
            f"{read} Counted: meetings the user organises that start on or after "
            f"{report.after:%Y-%m-%d %H:%M} UTC, and recurring ones that can still have an "
            "occurrence then.",
            highlight=False,
        )
        left_out = ", ".join(
            f"{report.left_out[reason]:,} {reason}" for reason in REASONS if report.left_out[reason]
        )
        if left_out:
            console.print(f"Not counted, of the events with attendees: {left_out}.",
                          highlight=False)
    if invitations == "none":
        console.print(
            "[yellow]The calendar workload is set to invite nobody "
            "(workloads.calendar.invitations: none): it migrates every event as an "
            "appointment, so a run sends none of these emails."
            + ("" if report.all_events else
               f" Set to `all` it would create every event with its attendees and send {every} "
               "(--all-events lists those)."),
            highlight=False,
        )
    elif not report.all_events:
        console.print(
            "[yellow]The calendar workload does not make this selection. With "
            "workloads.calendar.invitations: all it creates every event with its attendees, "
            f"which sends {every} (--all-events lists those).",
            highlight=False,
        )

    kinds = table("What the pass does")
    kinds.add_row("Creates a meeting with attendees: invitation", *numbers(sent))
    later = report.by_kind[UPDATE].emails + report.by_kind[CANCELLATION].emails
    if later:
        kinds.add_row(
            "Changes one occurrence of a series: update (at most)",
            *numbers(report.by_kind[UPDATE]),
        )
        kinds.add_row(
            "Deletes one occurrence of a series: cancellation (at most)",
            *numbers(report.by_kind[CANCELLATION]),
        )
        kinds.add_row("Total", *numbers(report.total), style="bold")
    console.print(kinds)
    if later:
        console.print(
            "The invitations are certain: Graph sends them when the event is created. The "
            "other two rows are upper bounds: the pass changes or deletes those occurrences "
            "as the meeting's organizer, and Exchange decides which changes it announces.",
            highlight=False,
        )

    shown = 20
    busiest = sorted(report.by_user.items(), key=lambda kv: (-kv[1].emails, kv[0]))
    if len(busiest) > 1:
        users = table(
            "Sender (source)" if len(busiest) <= shown
            else f"Sender (source; {shown} of {len(busiest)}, most first)",
            "Sends as (destination)",
        )
        for name, counts in busiest[:shown]:
            users.add_row(escape(name), escape(report.senders.get(name, "")), *numbers(counts))
        console.print(users)

    if report.external_domains:
        top = report.external_domains.most_common(10)
        more = len(report.external_domains) - len(top)
        console.print(
            "External emails by domain: "
            + escape(", ".join(f"{domain} {count:,}" for domain, count in top))
            + (f", and {more:,} more domain(s)" if more > 0 else ""),
            highlight=False,
        )
    own = ", ".join(sorted(report.internal_domains))
    console.print(
        "Counted as internal: the mapped accounts"
        + (f" and every address in {escape(own)}" if own else " only (no mapping names a domain)")
        + ". Name any other domain of your own with --internal-domain.",
        highlight=False,
    )


@app.command("record-accounts")
def record_accounts(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
) -> None:
    """Record each account's directory object id, without migrating anything.

    Run it before a domain cutover so renamed accounts are recognised afterwards;
    run it again after editing the config to check every account is still tied
    to its earlier migration.
    """
    from rich.markup import escape

    orch = _build_orchestrator(config)
    cfg = orch.config
    result = orch.record_accounts(_filter_users(cfg, user))

    recorded = result.total - result.failed
    console.print(f"[green]Recorded the account ids of {recorded} of {result.total} user(s).")
    if recorded and not result.with_source_id:
        console.print(
            f"[yellow]A '{cfg.source.type}' source has no directory id to record, so a renamed "
            "source account is not recognised on its own: tie it to its earlier name with "
            "users[].previous_source_id."
        )
    # Two different findings, and only one of them is fixed in the config.
    earlier = {u.source_id: u.previous_source_id for u in cfg.users}
    untied = [name for name in result.without_state if not earlier.get(name)]
    not_found = [name for name in result.without_state if earlier.get(name)]
    if untied:
        console.print(
            f"[yellow]{len(untied)} of them have nothing migrated under their source_id and "
            "name no previous_source_id:"
        )
        for name in untied:
            console.print(f"  {escape(name)}", highlight=False)
        console.print(
            "[yellow]That is expected before an account's first pass. After a rename it means "
            "the account is not tied to its earlier migration: set users[].previous_source_id "
            "before running a delta."
        )
    if not_found:
        console.print(
            f"[yellow]{len(not_found)} of them have nothing migrated under their source_id or "
            f"under their previous_source_id in {escape(str(cfg.state_db.resolve()))}:"
        )
        for name in not_found:
            console.print(
                f"  {escape(name)} (previous_source_id: {escape(str(earlier[name]))})",
                highlight=False,
            )
        console.print(
            "[yellow]The link is in the config; it is the state that is missing. Either these "
            "accounts were never migrated, or they were migrated with another state database "
            "or under another source_id. A delta is refused for them. Run a full pass for one "
            "only if nothing of it is at the destination yet: a full pass over an account that "
            "was migrated imports everything a second time."
        )
    if result.failed:
        console.print(
            f"[red]{result.failed} account(s) could not be recorded; see the lines above."
        )
        raise typer.Exit(1)


@app.command("provision-onedrive")
def provision_onedrive(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
    wait: Annotated[
        int,
        typer.Option(
            "--wait", min=0,
            help="Minutes to wait for the requested OneDrives to come online (0: request only)",
        ),
    ] = 10,
) -> None:
    """Create the OneDrive of every destination account that has none.

    Run it ahead of the files workload, which otherwise requests them one user
    at a time and waits for each. Run it again to see which are still missing.
    """
    from rich.markup import escape

    from .microsoft.onedrive import REQUIREMENTS

    orch = _build_orchestrator(config)
    try:
        result = orch.provision_onedrives(
            _filter_users(orch.config, user), wait_seconds=wait * 60
        )
    except httpx.HTTPStatusError as exc:  # e.g. the app may not read drives at all
        console.print(f"[red]{escape(_explain_graph_error(exc))}")
        raise typer.Exit(1) from exc

    shared = f"; {result.shared} shared mailbox(es) skipped" if result.shared else ""
    console.print(f"{result.existing} account(s) already have a OneDrive{shared}.")
    left = len(result.missing)
    names = escape(", ".join(result.missing[:10]) + (", ..." if left > 10 else ""))
    not_waited = bool(result.requested) and wait == 0
    if result.refused:
        console.print(
            f"[red]{left} account(s) have none, and SharePoint did not take the request to "
            f"create them: {escape(result.refused)}. To let the tool request them, "
            f"{REQUIREMENTS}. Or create them with Request-SPOPersonalSite in the SharePoint "
            f"Online Management Shell. Without one: {names}."
        )
    elif not_waited:
        console.print(
            f"[yellow]Asked SharePoint to create {result.requested}. It does that in the "
            "background; run this command again to see which are online."
        )
    elif left:
        console.print(
            f"[yellow]Asked SharePoint to create {result.requested}: {result.requested - left} "
            f"online, {left} not after {wait} min ({names}). SharePoint creates them in the "
            "background, usually within minutes, occasionally much later: run this command "
            "again to check. One that never appears belongs to an account with no license "
            "that includes OneDrive, or one that is blocked from signing in."
        )
    elif result.requested:
        console.print(
            f"[green]Asked SharePoint to create {result.requested}: all of them are online."
        )
    if result.failed:
        console.print(
            f"[red]{result.failed} destination account(s) were not found; see the lines above."
        )
    if result.failed or result.refused or (left and not not_waited):
        raise typer.Exit(1)


_DELETE_OPT = typer.Option(
    "--delete",
    help="Move the listed messages to the mailbox's Deleted Items (default: only list them)",
)


@app.command("cleanup-incomplete")
def cleanup_incomplete(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
    log_file: Annotated[
        list[Path] | None,
        typer.Option(
            "--log",
            help="Log of the earlier runs (repeatable). Default: the config's log_file",
        ),
    ] = None,
    output: Annotated[
        Path, typer.Option("--output", "-o", help="CSV of every copy the log names")
    ] = Path("cleanup_manifest.csv"),
    delete: Annotated[bool, _DELETE_OPT] = False,
) -> None:
    """List the incomplete message copies earlier runs left in destination
    mailboxes; with --delete, move them to Deleted Items.

    The copies are the ones the log names: imports that failed while adding
    attachments, before the tool took such a message back itself. A copy stays
    until its message has been migrated completely. Run it without --delete
    first and read the list.
    """
    from rich.markup import escape

    from . import cleanup as found

    cfg = _load_config(config)
    # Before logging is set up: that creates a missing log file, empty.
    logs = log_file or ([cfg.log_file] if cfg.log_file else [])
    if not logs:
        console.print(
            "[red]The config sets no log_file, so there is no log to read: name the log of "
            "the earlier runs with --log."
        )
        raise typer.Exit(1)
    for path in logs:
        if not path.is_file():
            console.print(
                f"[red]There is no log at {escape(str(path.resolve()))}. Nothing was checked. "
                "Run the command from the folder the earlier runs used, or name their log "
                "with --log."
            )
            raise typer.Exit(1)

    orch = _build_orchestrator(config)
    users = _filter_users(orch.config, user)
    try:
        with orch.dest_graph_client() as gc:
            result = found.cleanup_incomplete(
                orch.config, gc, logs, users, delete=delete, detail=output
            )
    except httpx.HTTPStatusError as exc:  # e.g. the app may not read the directory
        console.print(f"[red]{escape(_explain_graph_error(exc))}")
        raise typer.Exit(1) from exc

    names = escape(", ".join(str(p) for p in logs))
    if not result.logged:
        console.print(
            f"No import in {names} failed after it had created its message: there is "
            "nothing to clean up.",
            highlight=False,
        )
    else:
        elsewhere = (
            f" {result.other_accounts} of them in accounts outside this run (another "
            "--user, or an account that is not in the config or was not found)."
            if result.other_accounts else ""
        )
        console.print(
            f"{names} names {result.logged} incomplete copy(ies) left by failed imports."
            f"{elsewhere}",
            highlight=False,
        )
    if result.other_services:
        console.print(
            f"[yellow]{result.other_services} failed import(s) in the log were made on another "
            f"Graph service than this destination's ({escape(orch.config.destination.cloud)} "
            "cloud) and were not looked at: is this the log of this config?"
        )
    state_db = escape(str(orch.config.state_db.resolve()))
    wording = {
        found.REMOVE: "[bold]{n}[/bold] can be moved to Deleted Items: a complete copy of "
        "the message has been migrated since",
        found.REMOVED: "[green]{n} moved to Deleted Items",
        found.GONE: "{n} no longer there: moved to another folder or deleted since",
        found.IN_DELETED_ITEMS: "{n} in Deleted Items already, left there",
        found.NO_COMPLETE_COPY: "[yellow]{n} kept: the message has no complete copy yet. "
        "Run a pass that migrates it (migrator delta), then this command again",
        found.NOT_IN_STATE: "[yellow]{n} kept: " + state_db + " has no record of the "
        "message, so nothing says a complete copy exists",
        found.RECORDED: "{n} kept: the state database records them as the migrated copy",
        found.FAILED: "[red]{n} could not be checked or moved; see the lines above",
    }
    for outcome, text in wording.items():
        if result.outcomes[outcome]:
            # Not str.format: the state database path is part of one of the texts.
            count = str(result.outcomes[outcome])
            console.print("  " + text.replace("{n}", count), highlight=False)
    if sum(result.outcomes.values()):
        console.print(f"Each one is listed in {escape(str(output))}.", highlight=False)
    if result.outcomes[found.REMOVE]:
        console.print("Nothing was changed. Run the command again with --delete to move them.")
    if result.failed_accounts:
        console.print(
            f"[red]{result.failed_accounts} destination account(s) were not found; see the "
            "lines above."
        )
    if result.failed_accounts or result.outcomes[found.FAILED]:
        raise typer.Exit(1)


@app.command()
def dedupe(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
    output: Annotated[
        Path,
        typer.Option("--output", "-o", help="CSV of every duplicated message and its copies"),
    ] = Path("dedupe_manifest.csv"),
    delete: Annotated[bool, _DELETE_OPT] = False,
) -> None:
    """List duplicate messages in destination mailboxes; with --delete, move
    the extra copies to Deleted Items. Mail only.

    Two messages are duplicates when they are in the same folder and have the
    same Message-ID, sent time and subject. The copy with the most attachment
    content stays. Run it without --delete first and read the list.
    """
    from rich.markup import escape

    from . import dedupe as found

    orch = _build_orchestrator(config)
    users = _filter_users(orch.config, user)
    try:
        with orch.dest_graph_client() as gc:
            result = found.dedupe_mail(orch.config, gc, users, delete=delete, detail=output)
    except httpx.HTTPStatusError as exc:  # e.g. the app may not read the directory
        console.print(f"[red]{escape(_explain_graph_error(exc))}")
        raise typer.Exit(1) from exc

    read = f"Read {result.mailboxes} mailbox(es), {result.messages:,} message(s)"
    if result.extra:
        console.print(
            f"{read}: {result.duplicated:,} message(s) are in the same folder more than "
            f"once, as {result.extra:,} extra copy(ies).",
            highlight=False,
        )
    else:
        console.print(f"{read}: no message is in the same folder twice.", highlight=False)
    shown = 20
    busiest = sorted(result.by_user.items(), key=lambda kv: (-kv[1][1], kv[0]))
    if len(busiest) > 1:
        for name, (duplicated, extra) in busiest[:shown]:
            console.print(
                f"  {escape(name)}: {extra:,} extra copy(ies) of {duplicated:,} message(s)",
                highlight=False,
            )
        if len(busiest) > shown:
            console.print(f"  and {len(busiest) - shown} more mailbox(es)", highlight=False)
    if result.extra:
        console.print(
            f"Each message, the copy that stays and why are in {escape(str(output))}.",
            highlight=False,
        )
    if delete:
        if result.removed:
            console.print(f"[green]{result.removed:,} moved to Deleted Items.")
        if result.gone:
            console.print(f"{result.gone:,} were no longer there when it came to moving them.")
        if result.failed:
            console.print(
                f"[red]{result.failed:,} could not be moved; see the lines above."
            )
    elif result.extra:
        console.print(
            "Nothing was changed. Run the command again with --delete to move the extra "
            "copies to Deleted Items."
        )
    if result.failed_accounts:
        console.print(
            f"[red]{result.failed_accounts} mailbox(es) were not found or could not be read "
            "to the end (see the lines above), so there may be more duplicates than these."
        )
    if result.failed_accounts or result.failed:
        raise typer.Exit(1)


@app.command("dedupe-calendar")
def dedupe_calendar(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    user: Annotated[str | None, _USER_OPT] = None,
    output: Annotated[
        Path,
        typer.Option("--output", "-o", help="CSV of every duplicated event and its copies"),
    ] = Path("dedupe_calendar_manifest.csv"),
    delete: Annotated[
        bool,
        typer.Option(
            "--delete",
            help="Delete the extra copies that have no invitees and that the migration has "
            "no record of (default: only list them)",
        ),
    ] = False,
    invitations: Annotated[
        bool,
        typer.Option(
            "--invitations",
            help="Also take the invitations that a migrated copy of a meeting sent to a "
            "migrated colleague, where the colleague's own copy is next to it: declined "
            "without a response to the organizer",
        ),
    ] = False,
    limit: Annotated[
        int | None,
        typer.Option(
            "--limit", min=1, help="With --delete: remove at most this many copies in this run"
        ),
    ] = None,
) -> None:
    """List duplicate events in destination calendars; with --delete, remove
    the extra copies nobody is notified about.

    Two events are duplicates when they are in the same calendar and have the
    same subject, start, end, recurrence, location and text. A copy with
    invitees is never deleted (its invitees would get a cancellation), nor is
    the copy the state database records. A deleted event is not known to be
    recoverable: run it without --delete first and read the list.

    --invitations adds the invitations an earlier calendar pass caused: each
    meeting it wrote with invitees invited the colleagues on it again. Such an
    invitation is declined without a response, so its organizer is not told.
    Try it with --user and --limit 1 first.
    """
    from rich.markup import escape

    from . import dedupe_calendar as found

    orch = _build_orchestrator(config)
    users = _filter_users(orch.config, user)
    try:
        with orch.dest_graph_client() as gc:
            result = found.dedupe_calendars(
                orch.config, gc, users,
                delete=delete, invitations=invitations, limit=limit, detail=output,
            )
    except httpx.HTTPStatusError as exc:  # e.g. the app may not read the directory
        console.print(f"[red]{escape(_explain_graph_error(exc))}")
        raise typer.Exit(1) from exc

    read = (
        f"Read {result.mailboxes} mailbox(es), {result.calendars:,} calendar(s), "
        f"{result.events:,} event(s)"
    )
    if result.extra:
        console.print(
            f"{read}: {result.duplicated:,} event(s) are in the same calendar more than "
            f"once, as {result.extra:,} extra copy(ies).",
            highlight=False,
        )
    else:
        console.print(f"{read}: no event is in the same calendar twice.", highlight=False)
    shown = 20
    busiest = sorted(result.by_user.items(), key=lambda kv: (-kv[1][1], kv[0]))
    if len(busiest) > 1:
        for name, (duplicated, extra) in busiest[:shown]:
            console.print(
                f"  {escape(name)}: {extra:,} extra copy(ies) of {duplicated:,} event(s)",
                highlight=False,
            )
        if len(busiest) > shown:
            console.print(f"  and {len(busiest) - shown} more mailbox(es)", highlight=False)
    def invitations_among(count: int) -> str:
        return (
            f" ({count:,} of them invitations a migrated copy sent: declined without a "
            "response, not deleted)"
            if count else ""
        )

    wording = {
        found.REMOVE: "[bold]{n}[/bold] not removed in this run: the --limit was reached"
        if delete else
        "[bold]{n}[/bold] can be removed without anybody being notified"
        + invitations_among(result.to_decline),
        found.REMOVED: "[green]{n} removed[/green]" + invitations_among(result.declined),
        found.GONE: "{n} no longer there: deleted since the calendar was listed",
        found.KEPT_INVITEES: "[yellow]{n} kept: meetings with invitees, which are never "
        "deleted (a deleted meeting sends its invitees a cancellation)",
        found.KEPT_RECORDED: "[yellow]{n} kept: the state database records them as migrated "
        "copies, which the calendar job still updates",
        found.FAILED: "[red]{n} could not be checked or removed; see the lines above",
    }
    for outcome in found.OUTCOMES:
        if result.outcomes[outcome]:
            count = f"{result.outcomes[outcome]:,}"
            console.print("  " + wording[outcome].replace("{n}", count), highlight=False)
    if result.invitations_kept:
        console.print(
            f"  {result.invitations_kept:,} of the kept ones are invitations from someone else"
            + (
                "; the list says why each stays." if invitations else
                ". Add --invitations to see which of them a migrated copy of the meeting "
                "sent: those can be declined without a response."
            ),
            highlight=False,
        )
    if result.extra:
        console.print(
            f"Each event, its copies and what becomes of each are in {escape(str(output))}.",
            highlight=False,
        )
    if result.outcomes[found.REMOVE] and not delete:
        console.print(
            "Nothing was changed. Run the command again with --delete to remove the copies "
            "that can be; a deleted event is not known to be recoverable, so read the list "
            "first."
        )
    if result.calendars_skipped:
        console.print(
            f"{result.calendars_skipped} calendar(s) that belong to someone else or cannot be "
            "written to were not read.",
            highlight=False,
        )
    if result.failed_accounts:
        console.print(
            f"[red]{result.failed_accounts} mailbox(es) were not found or their calendars "
            "could not be read to the end (see the lines above), so there may be more "
            "duplicates than these."
        )
    if result.failed_accounts or result.outcomes[found.FAILED]:
        raise typer.Exit(1)


@app.command("init-config")
def init_config(
    source_type: Annotated[
        str,
        typer.Option(
            "--type",
            "-t",
            help="Source type: google_workspace | imap | microsoft365",
        ),
    ],
    tenant_id: Annotated[
        str, typer.Option("--tenant-id", help="Destination M365 tenant id")
    ],
    client_id: Annotated[
        str, typer.Option("--client-id", help="Destination Entra app client id")
    ],
    thumbprint: Annotated[
        str, typer.Option("--thumbprint", help="Destination certificate thumbprint")
    ],
    mapping: Annotated[
        Path | None,
        typer.Option("--mapping", "-m", help="User-mapping CSV (source_id,dest_id[,imap_*])"),
    ] = None,
    credentials_dir: Annotated[
        Path, typer.Option("--credentials-dir", help="Folder holding the JSON/PEM credentials")
    ] = Path("credentials"),
    output: Annotated[
        Path, typer.Option("--output", "-o", help="Where to write the generated config")
    ] = Path("config.yaml"),
    force: Annotated[
        bool, typer.Option("--force", help="Overwrite the output file if it exists")
    ] = False,
    # Source-specific options (only the relevant ones are required).
    admin_email: Annotated[
        str | None, typer.Option("--admin-email", help="[google_workspace] delegated admin email")
    ] = None,
    imap_host: Annotated[
        str | None, typer.Option("--imap-host", help="[imap] server hostname")
    ] = None,
    imap_port: Annotated[int, typer.Option("--imap-port", help="[imap] server port")] = 993,
    imap_ssl: Annotated[
        bool, typer.Option("--imap-ssl/--no-imap-ssl", help="[imap] use SSL")
    ] = True,
    source_tenant_id: Annotated[
        str | None, typer.Option("--source-tenant-id", help="[microsoft365] source tenant id")
    ] = None,
    source_client_id: Annotated[
        str | None, typer.Option("--source-client-id", help="[microsoft365] source app client id")
    ] = None,
    source_thumbprint: Annotated[
        str | None,
        typer.Option("--source-thumbprint", help="[microsoft365] source certificate thumbprint"),
    ] = None,
    # National cloud of each tenant (GCC uses the global endpoints).
    cloud: Annotated[
        str,
        typer.Option(
            "--cloud", help="Destination tenant cloud: global | gcc | gcc_high | dod | china"
        ),
    ] = "global",
    source_cloud: Annotated[
        str,
        typer.Option("--source-cloud", help="[microsoft365] source tenant cloud (same values)"),
    ] = "global",
    # Explicit credential overrides (resolve ambiguity in --credentials-dir).
    service_account_key: Annotated[
        Path | None, typer.Option("--service-account-key", help="Override discovered JSON key")
    ] = None,
    cert: Annotated[
        Path | None,
        typer.Option("--cert", help="Destination PEM private key (overrides discovery)"),
    ] = None,
    source_cert: Annotated[
        Path | None,
        typer.Option("--source-cert", help="Source PEM private key (overrides discovery)"),
    ] = None,
) -> None:
    """Scaffold a config.yaml from CLI inputs, a credentials/ folder, and a mapping CSV.

    Auto-discovers the service-account JSON and the certificate private-key
    PEM(s) in --credentials-dir, reads the user mappings from --mapping, and
    writes a validated config to --output.
    """
    from .configgen import (
        ConfigGenError,
        build_config_dict,
        check_key_files,
        discover_credentials,
        dump_config_yaml,
        parse_mapping_csv,
    )

    if output.exists() and not force:
        console.print(f"[red]{output} already exists. Pass --force to overwrite.")
        raise typer.Exit(1)

    try:
        creds = discover_credentials(
            credentials_dir,
            source_type,
            service_account_key=service_account_key,
            dest_cert=cert,
            source_cert=source_cert,
        )
        check_key_files(creds)

        if mapping is not None:
            users = parse_mapping_csv(mapping)
        else:
            console.print(
                "[yellow]No --mapping CSV given; writing a placeholder users[] entry to edit."
            )
            users = [{"source_id": "CHANGE_ME@source", "dest_id": "CHANGE_ME@dest"}]

        cfg = build_config_dict(
            source_type=source_type,
            creds=creds,
            users=users,
            dest_tenant_id=tenant_id,
            dest_client_id=client_id,
            dest_thumbprint=thumbprint,
            admin_email=admin_email,
            imap_host=imap_host,
            imap_port=imap_port,
            imap_ssl=imap_ssl,
            source_tenant_id=source_tenant_id,
            source_client_id=source_client_id,
            source_thumbprint=source_thumbprint,
            dest_cloud=cloud,
            source_cloud=source_cloud,
        )
    except ConfigGenError as exc:
        console.print(f"[red]{exc}")
        raise typer.Exit(1) from exc

    output.write_text(dump_config_yaml(cfg), encoding="utf-8")  # load_config reads UTF-8
    console.print(
        f"[green]Wrote {output} — source '{source_type}', {len(users)} user mapping(s)."
    )
    console.print("[dim]Review it, then run: migrator smoke-test --config " + str(output))


@app.command()
def validate(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
    output: Annotated[
        Path, typer.Option(help="Report output path")
    ] = Path("migration_report.html"),
) -> None:
    """Generate a validation report: source vs destination counts."""
    from .reporting import generate_report

    cfg = _load_config(config)
    _setup_logging(cfg.log_level, cfg.log_file)
    generate_report(cfg, output)
    console.print(f"[green]Report written to {output}")


@app.command("smoke-test")
def smoke_test(
    config: Annotated[Path, _CONFIG_OPT] = Path("config.yaml"),
) -> None:
    """Phase 0 smoke test: probe the configured source, then create+delete a test
    folder in the destination mailbox."""
    cfg = _load_config(config)
    _setup_logging(cfg.log_level, cfg.log_file)

    if not cfg.users:
        console.print("[red]No users configured.")
        raise typer.Exit(1)

    pilot = cfg.users[0]
    kind = " (shared mailbox)" if pilot.mailbox_type == "shared" else ""
    console.print(f"[bold]Smoke test: pilot user = {pilot.source_id} → {pilot.dest_id}{kind}")

    from rich.markup import escape

    from .auth.keyfile import KeyFileError
    from .auth.ms_auth import TokenError

    # What the smoke test exists to find — a wrong key file, a refused sign-in,
    # a pilot account that is not there, a missing permission — is a finding,
    # not a crash: print the line that says what to fix, not a traceback.
    for side, probe in (("source", _probe_source), ("destination", _probe_destination)):
        try:
            probe(cfg, pilot)
        except KeyFileError as exc:  # already names its tenant block
            finding = str(exc)
        except (TokenError, AccountNotReady) as exc:
            finding = f"{side}: {exc}"
        except httpx.HTTPStatusError as exc:
            finding = f"{side}: {_explain_graph_error(exc)}"
        else:
            continue
        console.print(f"[red]{escape(finding)}")
        raise typer.Exit(1)

    from .state.db import init_db, session_scope
    from .state.models import JobRun

    init_db(cfg.state_db)
    with session_scope() as s:
        s.add(JobRun(
            user_email=pilot.source_id, workload="smoke_test", mode="smoke", status="done",
        ))
    console.print("[bold green]Smoke test passed.")


def _probe_source(cfg: Config, pilot: UserMapping) -> None:
    stype = cfg.source.type
    if stype == "google_workspace":
        from .config import GoogleWorkspaceSourceConfig
        from .google.gmail import list_labels

        assert isinstance(cfg.source, GoogleWorkspaceSourceConfig)
        labels = list_labels(cfg.source, pilot.source_id)
        console.print(f"[green]Google OK — found {len(labels)} Gmail labels")
    elif stype == "imap":
        from .config import ImapSourceConfig
        from .connectors.imap import ImapSource

        assert isinstance(cfg.source, ImapSourceConfig)
        src = ImapSource(cfg.source)
        try:
            conn = src._connect(pilot)
            typ, data = conn.list()
            console.print(
                f"[green]IMAP OK — login succeeded, {len(data)} folders listed (status={typ})"
            )
        finally:
            src.close()
    elif stype == "microsoft365":
        from .config import Microsoft365SourceConfig

        assert isinstance(cfg.source, Microsoft365SourceConfig)
        orch = Orchestrator(cfg)
        with orch.source_graph_client() as gc:
            info = resolve_account(gc, pilot.source_id, "source_id", cfg.source)
            name = info.get("displayName", pilot.source_id)
            console.print(f"[green]M365 source OK — resolved {name}")
    else:
        console.print(f"[yellow]No source probe implemented for type '{stype}'")


def _explain_graph_error(exc: httpx.HTTPStatusError) -> str:
    """Graph's own error code + message, plus what it usually means here."""
    try:
        err = exc.response.json().get("error", {})
        code, message = str(err.get("code", "")), str(err.get("message", ""))
    except ValueError:  # not a JSON error body
        code, message = "", exc.response.text[:300]
    status = exc.response.status_code
    hint = ""
    if code == "MailboxNotEnabledForRESTAPI":
        hint = (
            " The account exists but has no Exchange Online mailbox: assign it a license "
            "(or wait for the mailbox to finish provisioning)."
        )
    elif status == 403:
        hint = (
            " The app registration lacks an application permission for this call, or admin "
            "consent has not been granted in this tenant (see Prerequisites in the README)."
        )
    elif status == 401:
        hint = " The token was not accepted: check the tenant block's `cloud`."
    return (
        f"Graph answered {status} {code} to {exc.request.method} {exc.request.url}: "
        f"{message}{hint}"
    )


def _probe_destination(cfg: Config, pilot: UserMapping) -> None:
    from .auth.ms_auth import MSTokenProvider

    tp = MSTokenProvider.from_config(cfg.destination)
    with GraphClient(tp) as gc:
        console.print(f"[dim]Destination cloud: {cfg.destination.cloud} ({gc.base_url})")
        user_info = resolve_account(gc, pilot.dest_id, "dest_id", cfg.destination)
        ms_id = user_info["id"]
        folder = gc.post(
            f"/users/{ms_id}/mailFolders", json={"displayName": "_migrator_smoke_test"}
        )
        folder_id = folder["id"]
        console.print(f"[green]Destination OK — created test folder id={folder_id}")
        gc.delete(f"/users/{ms_id}/mailFolders/{folder_id}")
        console.print("[green]Destination OK — deleted test folder")
