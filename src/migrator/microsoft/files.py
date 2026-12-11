from __future__ import annotations

import logging
import time
from urllib.parse import quote

import httpx

from ..config import Microsoft365DestinationConfig
from .accounts import AccountNotReady, describe_tenant
from .graph_client import GraphClient
from .onedrive import REQUIREMENTS, OneDriveRequestRefused, onedrive_exists, request_onedrive

log = logging.getLogger(__name__)

# Chunk size must be a multiple of 320 KiB; use 10 MiB
_CHUNK_SIZE = 10 * 1024 * 1024

# A OneDrive ("mysite") that was never opened does not exist: /users/{id}/drive
# 404s with "mysite not found". Once its creation is requested it comes online
# in seconds to a few minutes (occasionally much later), so poll for a while
# before giving the account up for this run.
_PROVISION_WAITS = (0, 5, 10, 20, 30, 30, 30, 30)  # ~2.5 min total

_NO_ONEDRIVE_AT_ALL = (
    "A shared mailbox has no OneDrive at all: set mailbox_type: shared on its users[] "
    "entry so the files workload skips it."
)


def ensure_onedrive(
    gc: GraphClient,
    ms_user_id: str,
    sign_in_name: str,
    tenant: Microsoft365DestinationConfig,
) -> None:
    """Return once the account's OneDrive exists, asking SharePoint to create
    it when it does not.

    `GET /users/{id}/drive` answers 404 "User's mysite not found" for an account
    whose OneDrive was never created. With app-only auth that request creates
    nothing (Graph provisions on it for delegated sign-ins only), so the first
    404 is followed by one request to SharePoint (`onedrive.request_onedrive`,
    by sign-in name) and the drive is then polled across _PROVISION_WAITS. The
    poll runs even when SharePoint refused the request: the tenant may be being
    provisioned by other means.

    A drive that is still missing raises `AccountNotReady` — one log line per
    user and the explanation once per run, instead of an opaque 404 on the
    first upload. Any other error is raised as it is."""
    refused: str | None = None
    for attempt, delay in enumerate(_PROVISION_WAITS, start=1):
        if delay:
            time.sleep(delay)
        if onedrive_exists(gc, ms_user_id):
            return
        if attempt > 1:
            log.info(
                "Still no OneDrive for %s (check %d of %d)",
                sign_in_name, attempt, len(_PROVISION_WAITS),
            )
            continue
        try:
            host = request_onedrive(gc, sign_in_name)
            log.info(
                "%s has no OneDrive yet — asked %s to create it; waiting for it to come online",
                sign_in_name, host,
            )
        except OneDriveRequestRefused as exc:
            refused = str(exc).rstrip(".")  # it is quoted mid-sentence below
            log.warning(
                "%s has no OneDrive and one could not be requested (%s) — waiting in case "
                "it is already being created",
                sign_in_name, refused,
            )

    if refused is None:
        raise AccountNotReady(
            "destination",
            f"the OneDrive of '{sign_in_name}' was requested but is not online yet",
            describe_tenant(gc, tenant),
            "SharePoint creates a requested OneDrive in the background: usually within "
            "minutes, occasionally much later. Run the files workload again for these "
            "users; nothing that was already migrated is repeated. One that never appears "
            "means the account has no license that includes OneDrive or is blocked from "
            f"signing in. {_NO_ONEDRIVE_AT_ALL}",
        )
    raise AccountNotReady(
        "destination",
        f"'{sign_in_name}' has no OneDrive",
        describe_tenant(gc, tenant),
        f"The tool could not request one: {refused}. To let it, {REQUIREMENTS}. Or create "
        "the OneDrives first (Request-SPOPersonalSite in the SharePoint Online Management "
        f"Shell, or each user opening OneDrive once) and run again. {_NO_ONEDRIVE_AT_ALL}",
    )


def _name_segment(file_name: str) -> str:
    """Percent-encode a file name for path-based addressing (`:/{name}:`).

    OneDrive allows `#` and `%` in names; left raw, `#` starts a URL fragment
    and silently truncates both the name and the `:/content` suffix."""
    return quote(file_name, safe="")

# `drive_root` is the full Graph path prefix to a drive, without a leading slash:
#   - OneDrive:   "users/<user-id>/drive"
#   - SharePoint: "drives/<drive-id>"
# `user_key` is the rate-limiter key (mailbox/user id, or drive id for SharePoint).


def ensure_folder(
    gc: GraphClient,
    drive_root: str,
    user_key: str,
    parent_id: str | None,
    folder_name: str,
) -> str:
    """Create folder if absent, return its driveItem ID.

    Children are listed with pagination and matched client-side: Graph's
    /children endpoint does not support $filter at all, and driveItem names are
    case-insensitively unique. On a 409 (nameAlreadyExists — a paging miss or a
    concurrent create) the folder is re-resolved instead of failing."""
    if parent_id:
        path = f"/{drive_root}/items/{parent_id}/children"
    else:
        path = f"/{drive_root}/root/children"

    existing = _find_child_folder(gc, path, user_key, folder_name)
    if existing:
        return existing

    body = {
        "name": folder_name,
        "folder": {},
        "@microsoft.graph.conflictBehavior": "fail",
    }
    try:
        result = gc.post(path, user_key=user_key, json=body)
        return str(result["id"])
    except httpx.HTTPStatusError as exc:
        if exc.response.status_code != 409:
            raise
        resolved = _find_child_folder(gc, path, user_key, folder_name)
        if resolved:
            return resolved
        raise


def create_folder(
    gc: GraphClient,
    drive_root: str,
    user_key: str,
    parent_id: str,
    folder_name: str,
) -> tuple[str, str]:
    """Create a folder that is new, and return (id, the name it got).

    Unlike `ensure_folder` this never hands back a folder that was already
    there: where the name is taken, OneDrive picks a free one ("Name 1"). For a
    caller that must have a folder of its own and records the id it was given."""
    result = gc.post(
        f"/{drive_root}/items/{parent_id}/children",
        user_key=user_key,
        json={
            "name": folder_name,
            "folder": {},
            "@microsoft.graph.conflictBehavior": "rename",
        },
    )
    return str(result["id"]), str(result.get("name") or folder_name)


def _find_child_folder(
    gc: GraphClient, path: str, user_key: str, folder_name: str
) -> str | None:
    target = folder_name.casefold()
    for page in gc.paginate(
        path, user_key=user_key, params={"$top": 200, "$select": "id,name,folder"}
    ):
        for item in page:
            if "folder" in item and str(item.get("name", "")).casefold() == target:
                return str(item["id"])
    return None


def upload_small_file(
    gc: GraphClient,
    drive_root: str,
    user_key: str,
    parent_id: str,
    file_name: str,
    content: bytes,
) -> str:
    # Simple upload is PUT-only (docs: driveitem-put-content); POST returns 405.
    result = gc.put_raw(
        f"/{drive_root}/items/{parent_id}:/{_name_segment(file_name)}:/content",
        data=content,
        user_key=user_key,
        headers={"Content-Type": "application/octet-stream"},
    )
    return str(result["id"])


def upload_large_file(
    gc: GraphClient,
    drive_root: str,
    user_key: str,
    parent_id: str,
    file_name: str,
    content: bytes,
    conflict: str = "rename",
) -> str:
    """Chunked upload session for files that may be large.

    `conflict` is what happens when the folder already holds that name:
    "rename" (the default: the new file gets a free name) or "replace", for a
    caller that owns the folder and may be writing the same file again."""
    session = gc.post(
        f"/{drive_root}/items/{parent_id}:/{_name_segment(file_name)}:/createUploadSession",
        user_key=user_key,
        json={"item": {"@microsoft.graph.conflictBehavior": conflict}},
    )
    upload_url: str = session["uploadUrl"]

    total = len(content)
    offset = 0
    result = None
    while offset < total:
        end = min(offset + _CHUNK_SIZE, total)
        chunk = content[offset:end]
        headers = {
            "Content-Length": str(len(chunk)),
            "Content-Range": f"bytes {offset}-{end - 1}/{total}",
            "Content-Type": "application/octet-stream",
        }
        result = gc.put_raw(upload_url, data=chunk, user_key=user_key, headers=headers)
        offset = end

    return str(result["id"]) if result else ""


def update_file_content(
    gc: GraphClient,
    drive_root: str,
    user_key: str,
    dest_id: str,
    content: bytes,
) -> None:
    """Replace the content of an existing driveItem in-place (delta updates)."""
    if len(content) <= _CHUNK_SIZE:
        url = f"/{drive_root}/items/{dest_id}/content"
        gc.put_raw(
            url, data=content, user_key=user_key,
            headers={"Content-Type": "application/octet-stream"},
        )
    else:
        session = gc.post(
            f"/{drive_root}/items/{dest_id}/createUploadSession",
            user_key=user_key,
            json={"item": {"@microsoft.graph.conflictBehavior": "replace"}},
        )
        upload_url: str = session["uploadUrl"]
        total = len(content)
        offset = 0
        while offset < total:
            end = min(offset + _CHUNK_SIZE, total)
            chunk = content[offset:end]
            gc.put_raw(upload_url, data=chunk, user_key=user_key, headers={
                "Content-Length": str(len(chunk)),
                "Content-Range": f"bytes {offset}-{end - 1}/{total}",
                "Content-Type": "application/octet-stream",
            })
            offset = end
