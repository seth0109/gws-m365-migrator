"""Ask SharePoint to create a destination account's OneDrive.

A OneDrive is a SharePoint "personal site" that is created the first time its
owner opens it. Graph does that on the owner's behalf on `GET /users/{id}/drive`
only for a delegated sign-in ("this request will automatically provision the
user's drive, when using delegated authentication" — graph/api/drive-get); for
the app-only tokens this tool uses, the request just answers 404. What works
without a user is the call behind `Request-SPOPersonalSite`:
`CreatePersonalSiteEnqueueBulk` on the tenant's SharePoint admin site, which
queues the site for a timer job.

It is SharePoint REST, not Graph, so it differs from every other call here:

- the token's audience is the admin site, and SharePoint only accepts an
  app-only token that was obtained with a certificate;
- the app needs the *SharePoint* application permissions Sites.FullControl.All
  and User.ReadWrite.All (the pair PnP documents for Request-PnPPersonalSite);
- Microsoft does not document the call for app-only use, and some tenants are
  reported to refuse it whatever is granted.

A refusal is therefore an expected answer: it is raised as
`OneDriveRequestRefused` for the caller to report, never as an HTTP error.
"""
from __future__ import annotations

import logging
import time
from collections.abc import Sequence
from typing import Any
from urllib.parse import urlsplit

import httpx

from ..auth.ms_auth import TokenError
from .graph_client import GraphClient

log = logging.getLogger(__name__)

_ENQUEUE = "/_api/SP.UserProfiles.ProfileLoader.GetProfileLoader/CreatePersonalSiteEnqueueBulk"
_JSON = "application/json;odata=nometadata"

# The most accounts one request may name (the limit Request-SPOPersonalSite documents).
MAX_PER_REQUEST = 200

# What has to be in place for SharePoint to take the request.
REQUIREMENTS = (
    "the destination app needs the SharePoint (not Graph) application permissions "
    "Sites.FullControl.All and User.ReadWrite.All with admin consent, Graph Sites.Read.All "
    "to find the SharePoint admin site, and certificate sign-in (SharePoint rejects an "
    "app-only token obtained with a client secret)"
)


class OneDriveRequestRefused(Exception):
    """The request was not accepted; `str()` says why, for the operator."""


def _said(resp: httpx.Response) -> str:
    """The reason in an error response, on one line. SharePoint REST answers
    {"odata.error": {"message": {"value": ..}}}, its token check a bare
    {"error_description": ..} or only an x-ms-diagnostics header, and Graph
    {"error": {"code": .., "message": ..}}."""
    try:
        body: Any = resp.json()
    except ValueError:
        body = None
    if isinstance(body, dict):
        err = body.get("odata.error") or body.get("error")
        if isinstance(err, dict):
            message = err.get("message")
            if isinstance(message, dict):
                message = message.get("value")
            if message or err.get("code"):
                return str(message or err["code"])
        if body.get("error_description"):
            return str(body["error_description"])
    return resp.headers.get("x-ms-diagnostics") or resp.text.strip()[:200] or "no reason given"


def admin_host(gc: GraphClient) -> str:
    """The tenant's SharePoint admin host, e.g. "contoso-admin.sharepoint.com".

    Read off the root site rather than built from a domain name: the SharePoint
    name is not always the onmicrosoft.com one, and the suffix follows the cloud
    (.sharepoint.us, .sharepoint-mil.us, .sharepoint.cn)."""
    try:
        root = gc.get("/sites/root", params={"$select": "webUrl"}, quiet_statuses=(401, 403))
    except httpx.HTTPStatusError as exc:
        raise OneDriveRequestRefused(
            f"Graph answered {exc.response.status_code} to GET /sites/root, where the "
            f"tenant's SharePoint address is read ({_said(exc.response)})"
        ) from exc
    except httpx.HTTPError as exc:
        raise OneDriveRequestRefused(
            f"the tenant's SharePoint address could not be read ({exc})"
        ) from exc
    web_url = str(root.get("webUrl") or "")
    name, _, rest = (urlsplit(web_url).hostname or "").partition(".")
    # The token below is only ever sent to a SharePoint Online host.
    if not (name and rest.startswith("sharepoint")):
        raise OneDriveRequestRefused(
            f"GET /sites/root gave no SharePoint address (webUrl: '{web_url}')"
        )
    return f"{name}-admin.{rest}"


def request_onedrives(gc: GraphClient, sign_in_names: Sequence[str]) -> str:
    """Queue the creation of these accounts' OneDrives and return the admin host
    that took the request. Raises `OneDriveRequestRefused` when it was not taken.

    Accepted is not created: SharePoint builds the sites later, and drops without
    a word a request for an account that has no OneDrive licence or may not sign
    in. An account that already has a OneDrive is ignored too, so asking again
    on a re-run does no harm. The names go out `MAX_PER_REQUEST` at a time; a
    refusal part-way says how many had been taken by then."""
    host = admin_host(gc)
    try:
        token = gc.token_for(f"https://{host}/.default")
    except TokenError as exc:
        raise OneDriveRequestRefused(f"no token for {host} ({exc})") from exc
    for start in range(0, len(sign_in_names), MAX_PER_REQUEST):
        try:
            _enqueue(gc, host, token, sign_in_names[start : start + MAX_PER_REQUEST])
        except OneDriveRequestRefused as exc:
            if not start:
                raise
            raise OneDriveRequestRefused(
                f"{exc} (after the first {start} of {len(sign_in_names)} accounts were accepted)"
            ) from exc
    return host


def request_onedrive(gc: GraphClient, sign_in_name: str) -> str:
    """`request_onedrives` for one account."""
    return request_onedrives(gc, [sign_in_name])


def _enqueue(gc: GraphClient, host: str, token: str, sign_in_names: Sequence[str]) -> None:
    try:
        gc.post(
            f"https://{host}{_ENQUEUE}",
            json={"emailIDs": list(sign_in_names)},
            # Not a Graph URL, so the client adds no headers of its own.
            headers={"Authorization": f"Bearer {token}", "Accept": _JSON, "Content-Type": _JSON},
            quiet_statuses=(401, 403),
        )
    except httpx.HTTPStatusError as exc:
        raise OneDriveRequestRefused(
            f"{host} answered {exc.response.status_code}: {_said(exc.response)}"
        ) from exc
    except httpx.HTTPError as exc:
        raise OneDriveRequestRefused(f"{host} could not be reached ({exc})") from exc
    except ValueError:
        pass  # accepted, with a body that is not JSON


def _is_mysite_missing(resp: httpx.Response) -> bool:
    """True if a 404 is the 'OneDrive not provisioned yet' signal (vs. a real
    missing-resource error like a bad user id)."""
    if resp.status_code != 404:
        return False
    text = resp.text.lower()
    return "mysite" in text or "resourcenotfound" in text


def onedrive_exists(gc: GraphClient, ms_user_id: str) -> bool:
    """Whether the account has a OneDrive. False only for the 404 Graph gives
    for one that was never created ("mysite not found"); any other error is
    raised as it is."""
    try:
        gc.get(
            f"/users/{ms_user_id}/drive",
            params={"$select": "id"},
            user_key=ms_user_id,
            quiet_statuses=(404,),  # the expected answer while there is no drive
        )
        return True
    except httpx.HTTPStatusError as exc:
        if _is_mysite_missing(exc.response):
            return False
        if exc.response.status_code == 404:  # quietened above: keep the reason
            log.error("Graph GET /users/%s/drive -> 404: %s", ms_user_id, exc.response.text)
        raise


def wait_for_onedrives(
    gc: GraphClient, missing: dict[str, str], wait_seconds: float, poll_seconds: float = 30.0
) -> None:
    """Check the accounts in `missing` (object id -> sign-in name) every
    `poll_seconds` until each has its OneDrive or `wait_seconds` have passed.
    An account whose drive came online is removed from `missing`; what is left
    when this returns still has none."""
    requested, left = len(missing), float(wait_seconds)
    while missing and left > 0:
        pause = min(poll_seconds, left)
        started = time.monotonic()
        time.sleep(pause)
        for account_id in list(missing):
            if onedrive_exists(gc, account_id):
                del missing[account_id]
        log.info(
            "%d of %d requested OneDrive(s) online", requested - len(missing), requested
        )
        # A round over many accounts takes time of its own: count it.
        left -= max(pause, time.monotonic() - started)
