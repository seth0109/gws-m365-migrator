from __future__ import annotations

import logging
from functools import partial
from typing import Any

import httpx

from ..connectors.base import SourceMessage, parse_mail_state
from ..context import JobContext
from ..microsoft.mail import (
    IncompleteImport,
    Keeper,
    OmittedAttachment,
    attachments_over_limit,
    discard_message,
    ensure_mail_folder,
    import_message,
    message_label,
    patch_message_flags,
    resolve_folder_segment,
    set_message_state,
)
from ..state.db import (
    NOTE_LEFT_OUT,
    NOTE_SAVED,
    ItemState,
    get_item_state,
    session_scope,
    upsert_folder,
    upsert_item,
)
from .cursors import advance_cursor, delta_since
from .mail_attachments import ROOT_FOLDER, AttachmentStore

log = logging.getLogger(__name__)


def run_mail(ctx: JobContext) -> None:
    ctx.require_capability("mail")
    user = ctx.user

    if ctx.mode == "whatif":
        _whatif_mail(ctx)
        return

    gc = ctx.dest_gc
    assert gc is not None, "GraphClient required outside whatif mode"

    # Without a seeded cursor a "delta" would silently re-scan the whole
    # mailbox; this raises instead (before any destination call).
    since = delta_since(ctx, "mail", "mail", "mail")

    ms_user = gc.get(f"/users/{user.dest_id}", params={"$select": "id,userPrincipalName"})
    ms_user_id: str = ms_user["id"]

    import_mode: str = ctx.config.workloads.mail.import_mode
    oversize: str = ctx.config.workloads.mail.oversize_attachments
    # "onedrive": what the mailbox cannot take goes to its owner's OneDrive.
    # Nothing is asked of the drive until an attachment needs it.
    store: AttachmentStore | None = None
    if oversize == "onedrive":
        store = AttachmentStore(
            gc, ctx.config.destination, user, ms_user_id,
            ms_user.get("userPrincipalName") or user.dest_id,
        )
    folder_cache: dict[str, str] = {}  # folder_path → graph_folder_id

    def _get_folder(path: str) -> str:
        if path in folder_cache:
            return folder_cache[path]
        parts = path.split("\\")
        parent_id: str | None = None
        for i, part in enumerate(parts):
            current_path = "\\".join(parts[: i + 1])
            if current_path in folder_cache:
                parent_id = folder_cache[current_path]
                continue
            # Route a top-level system folder (Inbox/SentItems/...) to its
            # well-known Graph folder id instead of creating a duplicate.
            wk = resolve_folder_segment(part, is_top_level=(i == 0))
            fid = wk if wk is not None else ensure_mail_folder(gc, ms_user_id, part, parent_id)
            folder_cache[current_path] = fid
            with session_scope() as s:
                upsert_folder(s, user.source_id, "mail", current_path, fid, current_path)
            parent_id = fid
        return folder_cache[path]

    def _import_into(
        folder_id: str,
        msg: SourceMessage,
        omitted: list[OmittedAttachment] | None = None,
        keep: Keeper | None = None,
    ) -> str:
        dest = import_message(
            gc, ms_user_id, folder_id, msg.raw_mime,
            is_read=msg.is_read, is_flagged=msg.is_flagged,
            categories=msg.categories or None, mode=import_mode,
            oversize=oversize, omitted=omitted, keep=keep,
        )
        if import_mode == "mime":
            # MIME creates can't carry flags; patch after the fact. A patch
            # failure must not fail the item — the message is already imported,
            # and a "failed" status would re-import it as a duplicate on rerun.
            try:
                patch_message_flags(
                    gc, ms_user_id, dest,
                    is_read=msg.is_read, categories=msg.categories or None,
                    is_flagged=msg.is_flagged,
                )
            except Exception as exc:  # noqa: BLE001 - best-effort flag fidelity
                log.warning("Flags patch failed for %s (message imported): %s",
                            msg.source_id, exc)
        return dest

    # Delta only: a message that is already migrated and whose read/flag/category
    # state has changed at the source since it was recorded gets that change
    # re-applied. A full pass stays a pure idempotent skip.
    replay = ctx.mode == "delta" and ctx.config.workloads.mail.replay_read_state
    replayed = gone = 0

    def _replay_state(
        msg: SourceMessage, dest_id: str, recorded: str | None, note: str | None
    ) -> None:
        """Best-effort: never fails the item or holds the cursor."""
        nonlocal replayed, gone
        changes: dict[str, Any] = {
            "is_read": msg.is_read,
            "is_flagged": msg.is_flagged,
            "categories": sorted(msg.categories),
        }
        before = parse_mail_state(recorded)
        if before is not None:
            # Send only what changed at the source, so anything the user has
            # since set on the other aspects in the new mailbox is left alone.
            was_read, was_flagged, had_categories = before
            if was_read == msg.is_read:
                del changes["is_read"]
            if was_flagged == msg.is_flagged:
                del changes["is_flagged"]
            if sorted(had_categories) == changes["categories"]:
                del changes["categories"]
        try:
            set_message_state(gc, ms_user_id, dest_id, **changes)
            replayed += 1
        except httpx.HTTPStatusError as exc:
            if exc.response.status_code != 404:
                log.warning("Could not update read/flag state of %s (retried on the next "
                            "delta): %s", msg.source_id, exc)
                return
            # Moved or deleted in the new mailbox: its id there changed or it is
            # gone. That was the user's doing; record the state and move on.
            gone += 1
        except Exception as exc:  # noqa: BLE001 - fidelity extra, not a migration failure
            log.warning("Could not update read/flag state of %s (retried on the next "
                        "delta): %s", msg.source_id, exc)
            return
        with session_scope() as s:
            upsert_item(
                s, user.source_id, "mail", msg.source_id,
                source_hash=msg.state_hash, dest_id=dest_id, status="done",
                last_error=note,  # what the copy is missing stays on record
            )

    caught_up = 0  # messages migrated earlier whose attachments this pass saved

    def _catch_up(msg: SourceMessage, state: ItemState) -> str | None:
        """A message an earlier pass migrated with a note in place of an
        attachment: read it from the source again and put the attachment in
        the OneDrive now. Returns the note to keep on record from here on.
        Best-effort: the message is migrated, so nothing here fails the item
        or holds the cursor, and the copy in the mailbox is not touched."""
        nonlocal caught_up
        note = state.last_error
        assert store is not None
        if not store.available() or msg.fetch_error:
            return note
        try:
            raw = msg.raw_mime
            if not raw and msg.load_mime is not None:
                raw = msg.load_mime() or b""
            if not raw:  # no longer at the source
                return note
            parts = attachments_over_limit(raw)
            if not parts:
                return note
            keeper = store.for_message(msg.source_id, partial(message_label, raw))
            omitted = [
                OmittedAttachment(name, len(data), keeper.save(name, content_type, data))
                for name, content_type, data in parts
            ]
            subject = msg.subject or message_label(raw)[0]
        except Exception as exc:  # noqa: BLE001 - an extra for a migrated message
            log.warning(
                "Could not save the attachments of message %s to OneDrive (retried on "
                "the next pass): %s", msg.source_id, exc,
            )
            return note
        saved = _note(subject, omitted)
        if saved != note:
            with session_scope() as s:
                upsert_item(
                    s, user.source_id, "mail", msg.source_id,
                    source_hash=state.source_hash, dest_id=state.dest_id, status="done",
                    last_error=saved,
                )
        if all(o.saved_to for o in omitted):
            caught_up += 1
        return saved

    failures = 0
    incomplete = left_out = 0  # messages imported without an attachment; attachments
    for msg in ctx.track(ctx.source.iter_messages(user, since), "mail"):
        with session_scope() as s:
            state = get_item_state(s, user.source_id, "mail", msg.source_id)
        if state is not None and state.status == "done":
            note = state.last_error
            if store is not None and note and NOTE_LEFT_OUT in note:
                note = _catch_up(msg, state)
            if (
                replay and msg.state_hash and state.dest_id
                and state.source_hash != msg.state_hash
            ):
                _replay_state(msg, state.dest_id, state.source_hash, note)
            continue
        # Not migrated yet, or failed in an earlier pass: every pass that lists
        # the message tries it again. A destination id on a failed row is an
        # incomplete copy that an earlier attempt created and could not remove.
        leftover = state.dest_id if state is not None else None

        if msg.load_mime is not None and not msg.fetch_error:
            # Lazy body: read from the source only now that the message is known
            # to need importing, so a re-run does not download migrated mail.
            try:
                raw = msg.load_mime()
            except Exception as exc:  # noqa: BLE001 - source read failed for this item
                msg.fetch_error = str(exc)
            else:
                if raw is None:
                    # Deleted between list and fetch — nothing to migrate.
                    log.warning("Message %s vanished before fetch — skipping", msg.source_id)
                    continue
                msg.raw_mime = raw

        if msg.fetch_error:
            # The connector could not read this message from the source. Fail
            # just this item (holding the cursor) rather than the whole mailbox.
            failures += 1
            log.error("Failed to fetch message %s from source: %s", msg.source_id, msg.fetch_error)
            with session_scope() as s:
                upsert_item(
                    s, user.source_id, "mail", msg.source_id,
                    status="failed", dest_id=leftover, last_error=msg.fetch_error,
                )
            continue

        folder_paths = msg.folder_paths or ["Inbox"]
        omitted: list[OmittedAttachment] = []
        keep: Keeper | None = None
        if store is not None:
            keep = store.for_message(
                msg.source_id, partial(message_label, msg.raw_mime)
            ).save
        try:
            if leftover:
                # Removed before the import, never after: if it cannot be
                # removed the item fails again and the mailbox stays at one
                # copy, rather than gaining a second.
                discard_message(gc, ms_user_id, leftover)
                leftover = None
            dest_id = _import_into(_get_folder(folder_paths[0]), msg, omitted, keep)
        except Exception as exc:
            failures += 1
            if isinstance(exc, IncompleteImport):
                leftover = exc.dest_id
            log.error("Failed message %s: %s", msg.source_id, exc)
            with session_scope() as s:
                upsert_item(
                    s, user.source_id, "mail", msg.source_id,
                    status="failed", dest_id=leftover, last_error=str(exc),
                )
            continue

        # The message now exists at the destination: record done immediately so
        # nothing after this point can re-import it as a duplicate on rerun.
        with session_scope() as s:
            upsert_item(
                s, user.source_id, "mail", msg.source_id,
                # The state just written at the destination, when the connector
                # can report it again later (see _replay_state); else the
                # Message-ID.
                source_hash=msg.state_hash or msg.dedup_hash or None,
                dest_id=dest_id, status="done",
                # Done, and it stays done — but not whole: say what is missing,
                # and what is in the OneDrive instead of in the message.
                last_error=_note(
                    msg.subject or (message_label(msg.raw_mime)[0] if omitted else ""),
                    omitted,
                ),
            )
        missing = [o for o in omitted if not o.saved_to]
        if missing:
            incomplete += 1
            left_out += len(missing)
            log.warning(
                "Message %s imported without %s",
                msg.source_id, ", ".join(str(o) for o in missing),
            )
        if len(missing) < len(omitted):
            log.info(
                "Message %s imported with %s in the OneDrive instead",
                msg.source_id, ", ".join(str(o) for o in omitted if o.saved_to),
            )

        # Best-effort extra copies (multi_label_policy="duplicate"): the primary
        # copy is safe, so log-and-continue rather than flip the item to failed.
        for folder_path in folder_paths[1:]:
            try:
                _import_into(_get_folder(folder_path), msg, keep=keep)
            except Exception as exc:  # noqa: BLE001 - primary copy already imported
                log.warning("Extra folder copy %s failed for %s (primary imported): %s",
                            folder_path, msg.source_id, exc)

    if replayed or gone:
        left_alone = (
            f"; {gone} more were moved or deleted in the new mailbox and left alone"
            if gone else ""
        )
        log.info(
            "Read/flag state replayed onto %d already-migrated message(s) for %s%s",
            replayed, user.source_id, left_alone,
        )

    if store is not None and store.saved:
        earlier = (
            f"; {caught_up} of the messages had been migrated without them by an earlier pass"
            if caught_up else ""
        )
        log.info(
            "%d attachment(s) over 3 MB of %s are in the OneDrive of %s, under '%s'%s",
            store.saved, user.source_id, user.dest_id, ROOT_FOLDER, earlier,
        )

    if incomplete:
        log.warning(
            "%d message(s) for %s were imported without %d attachment(s) over 3 MB: the "
            "destination cloud has no way to take them through Graph. Each has a short "
            "text file in its place, and `migrator validate` lists them. %s",
            incomplete, user.source_id, left_out,
            "They could not be saved to the OneDrive either (see above); a later pass "
            "that lists these messages tries again."
            if store is not None else
            "workloads.mail.oversize_attachments: onedrive saves such attachments to the "
            "user's OneDrive; fail leaves the messages unmigrated instead.",
        )

    advance_cursor(ctx, "mail", failures, "message(s)")


def _note(subject: str, omitted: list[OmittedAttachment]) -> str | None:
    """What is recorded on a migrated message about the attachments it does
    not carry: the ones that are nowhere at the destination, and the ones that
    are in the owner's OneDrive (all of a message's are in one folder)."""
    if not omitted:
        return None
    missing = [str(o) for o in omitted if not o.saved_to]
    saved = [o for o in omitted if o.saved_to]
    said: list[str] = []
    if missing:
        said.append(NOTE_LEFT_OUT + ", ".join(missing))
    if saved:
        said.append(f"{NOTE_SAVED}'{saved[0].saved_to}': " + ", ".join(str(o) for o in saved))
    note = "; ".join(said)
    return f"{note} | subject: {subject}" if subject else note


def _whatif_mail(ctx: JobContext) -> None:
    import migrator as _pkg

    manifest = _pkg._current_manifest
    assert manifest is not None, "ManifestWriter must be set in whatif mode"
    user = ctx.user

    for msg in ctx.track(ctx.source.inventory_messages(user), "mail"):
        folder_paths = msg.folder_paths or ["Inbox"]
        primary = folder_paths[0]
        notes_parts = []
        if len(folder_paths) > 1:
            notes_parts.append(f"folders: {primary}+{len(folder_paths) - 1} more")
        if msg.categories:
            notes_parts.append(f"categories: {','.join(msg.categories)}")
        if not msg.is_read:
            notes_parts.append("unread")
        if msg.is_flagged:
            notes_parts.append("starred")

        manifest.add(
            source_user=user.source_id,
            dest_user=user.dest_id,
            workload="mail",
            source_id=msg.source_id,
            source_path=primary,
            name=msg.subject or "(no subject)",
            size_bytes=msg.size_bytes,
            modified_time=msg.date,
            notes="; ".join(notes_parts) or (f"from={msg.sender}" if msg.sender else ""),
        )
