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

from typing import Any
from urllib.parse import urlsplit

import httpx

from ..auth.ms_auth import TokenError
from .graph_client import GraphClient

_ENQUEUE = "/_api/SP.UserProfiles.ProfileLoader.GetProfileLoader/CreatePersonalSiteEnqueueBulk"
_JSON = "application/json;odata=nometadata"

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


def request_onedrive(gc: GraphClient, sign_in_name: str) -> str:
    """Queue the creation of one account's OneDrive and return the admin host
    that took the request. Raises `OneDriveRequestRefused` when it was not taken.

    Accepted is not created: SharePoint builds the site later, and drops without
    a word a request for an account that has no OneDrive licence or may not sign
    in. An account that already has a OneDrive is ignored too, so asking again
    on a re-run does no harm."""
    host = admin_host(gc)
    try:
        token = gc.token_for(f"https://{host}/.default")
    except TokenError as exc:
        raise OneDriveRequestRefused(f"no token for {host} ({exc})") from exc
    try:
        gc.post(
            f"https://{host}{_ENQUEUE}",
            json={"emailIDs": [sign_in_name]},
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
    return host
