"""An account that was renamed between two passes is still the same account.

Everything a pass records — what was migrated and where it went (`ItemMap`,
`FolderMap`), and where the next delta starts (`SyncCursor`) — is filed under
the mapping's `source_id`. A domain cutover changes that name for every user:
the domain leaves the source tenant, so each source account gets a new sign-in
name, and the config has to follow. Left alone, the renamed mapping has no
state: a delta finds no cursor, and a full pass imports the whole mailbox a
second time.

Before a user's job starts, `adopt_earlier_state` therefore re-files the state
of the earlier name under the current one. It learns the earlier name in one of
two ways:

- `users[].previous_source_id` — the operator says so. Works for every source.
- the source account's directory object id, which a rename does not change.
  Every run records the ids a mapping resolved to (`AccountLink`), so a mapping
  that resolves to an id already recorded under a name the config no longer
  has is that account under its new name. Only sources that can tell (a
  Microsoft 365 tenant) report an id, and only a run made before the rename
  can have recorded it — `previous_source_id` covers the rest.

The destination needs no link: `dest_id` is not a key of anything, and the ids
recorded for migrated items belong to the mailbox and the drive, not to the
sign-in name. Editing `dest_id` is enough.
"""
from __future__ import annotations

import logging

from sqlalchemy.orm import Session

from ..config import UserMapping
from .db import (
    accounts_recorded_for,
    has_state,
    record_account,
    rename_user,
    session_scope,
    state_key,
)

log = logging.getLogger(__name__)


def adopt_earlier_state(
    user: UserMapping,
    configured: set[str],
    source_account_id: str | None,
    dest_account_id: str | None,
) -> None:
    """Re-file what `user`'s account was migrated as under its current
    `source_id`, then record the account ids this run resolved.

    `configured` is every `source_id` in the config: a name that is still mapped
    keeps its own state. Raises `db.StateConflict` when the operator named an
    earlier id but a pass has already run under the new one."""
    current = user.source_id
    with session_scope() as s:
        earlier = _declared(s, user) or _recognised(
            s, user, configured, source_account_id, dest_account_id
        )
        if earlier:
            moved = rename_user(s, earlier, current)
            log.info(
                "%s is the account migrated as %s: its state (%s row(s)) is now filed under "
                "%s, so this run continues that migration",
                current, earlier, f"{moved:,}", current,
            )
        record_account(s, current, source_account_id, dest_account_id)


def _declared(s: Session, user: UserMapping) -> str | None:
    """The name `previous_source_id` points at, when state is filed under it."""
    if not user.previous_source_id:
        return None
    earlier = state_key(s, user.previous_source_id)
    if earlier is None or earlier == user.source_id:
        if not has_state(s, user.source_id):
            log.warning(
                "%s: nothing is recorded under previous_source_id '%s'. It must be the "
                "source_id the earlier passes ran with; as it stands this account is "
                "treated as never migrated",
                user.source_id, user.previous_source_id,
            )
        return None
    return earlier


def _recognised(
    s: Session,
    user: UserMapping,
    configured: set[str],
    source_account_id: str | None,
    dest_account_id: str | None,
) -> str | None:
    """The name this same source account was migrated under, when the directory
    says it is the same account and nothing speaks against continuing."""
    if not source_account_id or has_state(s, user.source_id):
        return None
    earlier = [
        link
        for link in accounts_recorded_for(s, source_account_id)
        if link.user_email not in configured and has_state(s, link.user_email)
    ]
    if len(earlier) != 1:
        return None
    link = earlier[0]
    if link.dest_account_id and dest_account_id and link.dest_account_id != dest_account_id:
        # Same source account, but mapped to another destination account than the
        # one its state describes: that is a new migration, not a rename.
        log.warning(
            "%s was migrated as %s, but into a different destination account than %s. "
            "Its earlier state is left alone and this mapping starts from nothing",
            user.source_id, link.user_email, user.dest_id,
        )
        return None
    return link.user_email
