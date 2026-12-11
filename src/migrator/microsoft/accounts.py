"""Is the account a user mapping names usable in its tenant?

`GET /users/{id}` answering 404 is the commonest finding against a new pair of
tenants: the account is not there under that sign-in name, or has not been
created yet. `smoke-test` asks for the pilot mapping; the orchestrator asks for
every user before that user's job starts. A run over many users then reports an
unusable account in one line instead of a stack trace per user, and an account
without a mailbox is found before the job reads a source mailbox it has nowhere
to write.
"""
from __future__ import annotations

from typing import Any, Literal

import httpx

from ..config import Microsoft365DestinationConfig, Microsoft365SourceConfig
from .graph_client import GraphClient

# Workloads that are written into the account's Exchange Online mailbox.
MAILBOX_WORKLOADS = frozenset({"mail", "contacts", "calendar"})


class AccountNotReady(Exception):
    """An account a mapping names cannot be used in its tenant.

    `str()` is the whole finding. A run over many users logs `brief` once per
    user and `remedy` once per run, so the explanation is not repeated."""

    def __init__(
        self,
        side: Literal["source", "destination"],
        problem: str,
        tenant: str,
        advice: str,
        hints: str = "",
    ) -> None:
        super().__init__(f"{problem} in {tenant}. {advice}{hints}")
        self.side = side
        self.brief = f"{problem}.{hints}"
        self.remedy = f"{side.capitalize()} {tenant}: {advice}"


def describe_tenant(
    gc: GraphClient, tenant: Microsoft365SourceConfig | Microsoft365DestinationConfig
) -> str:
    return f"tenant {tenant.tenant_id} ({tenant.cloud} cloud, {gc.base_url})"


def resolve_account(
    gc: GraphClient,
    user_id: str,
    field: Literal["source_id", "dest_id"],
    tenant: Microsoft365SourceConfig | Microsoft365DestinationConfig,
    *,
    sample_names: bool = True,
) -> dict[str, Any]:
    """GET /users/{id} for one end of a mapping. A 404 is explained, with the
    sign-in names the tenant does have, instead of raised raw. Reads only, so it
    is safe on the source side."""
    try:
        info: dict[str, Any] = gc.get(
            f"/users/{user_id}",
            params={"$select": "id,displayName,userPrincipalName"},
            quiet_statuses=(404,),
        )
        return info
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code != 404:
            raise
        raise AccountNotReady(
            "source" if field == "source_id" else "destination",
            f"no user '{user_id}'",
            describe_tenant(gc, tenant),
            f"users[].{field} must be the account's sign-in name (userPrincipalName) or "
            "object id in that tenant — a mail alias does not resolve — and the account "
            "must already exist: the tool does not create users or mailboxes.",
            sign_in_name_hints(gc, user_id, sample=sample_names),
        ) from exc


def sign_in_name_hints(gc: GraphClient, user_id: str, *, sample: bool = True) -> str:
    """Sign-in names read from the tenant that may be the one that was meant.
    With `sample`, a few of the tenant's names when none is similar."""

    def names(**params: str) -> list[str]:
        data = gc.get("/users", params={"$select": "userPrincipalName", "$top": "5", **params})
        return [u["userPrincipalName"] for u in data.get("value", []) if u.get("userPrincipalName")]

    local = user_id.split("@", 1)[0].replace("'", "''")  # OData string literal
    try:
        if local and (found := names(**{"$filter": f"startswith(userPrincipalName,'{local}')"})):
            return f" Similar sign-in names there: {', '.join(found)}."
        if not sample:
            return ""
        if found := names():
            return f" Sign-in names in that tenant look like: {', '.join(found)}."
    except httpx.HTTPError:
        return ""
    return " The app could not list any user in that tenant."


def require_mailbox(
    gc: GraphClient,
    ms_user_id: str,
    user_id: str,
    tenant: Microsoft365DestinationConfig,
) -> None:
    """Raise AccountNotReady when a destination account has no mailbox.

    An account that exists but is unlicensed (or whose mailbox is still being
    provisioned) answers 404 to every mailbox call. Without this check a mail
    job would read the whole source mailbox and fail each message in turn."""
    try:
        gc.get(
            f"/users/{ms_user_id}/mailFolders",
            params={"$select": "id", "$top": "1"},
            user_key=ms_user_id,
            quiet_statuses=(404,),
        )
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code != 404:
            raise
        try:
            code = str(exc.response.json().get("error", {}).get("code", ""))
        except ValueError:  # not a JSON error body
            code = ""
        answered = f"404 {code}".strip()
        raise AccountNotReady(
            "destination",
            f"'{user_id}' has no mailbox (Graph answered {answered})",
            describe_tenant(gc, tenant),
            "The account exists, but mail, contacts and calendar are written into an "
            "Exchange Online mailbox: assign the account a license, wait for the mailbox "
            "to be provisioned, then run again.",
        ) from exc
