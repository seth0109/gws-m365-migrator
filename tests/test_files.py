"""Tests for the OneDrive/SharePoint files writer.

Provisioning: a destination user's OneDrive does not exist until it is opened
or requested, so /users/{id}/drive 404s with "User's mysite not found".
ensure_onedrive must ask SharePoint to create it (once, and only when it is
missing), wait for it, and report an account that still has none in a way the
orchestrator can log as one line (tests/test_onedrive.py covers the request).

Folders: Graph's /children endpoint does not support $filter, so ensure_folder
must paginate and match client-side (case-insensitively) and recover from a 409
nameAlreadyExists. Simple upload must be PUT (POST is 405 per Graph docs).
"""
from __future__ import annotations

from collections.abc import Iterator
from typing import Any

import httpx
import pytest

from migrator.config import Microsoft365DestinationConfig
from migrator.microsoft.accounts import AccountNotReady
from migrator.microsoft.files import (
    _PROVISION_WAITS,
    ensure_folder,
    ensure_onedrive,
    upload_large_file,
    upload_small_file,
)
from migrator.microsoft.graph_client import GraphClient
from migrator.microsoft.onedrive import _is_mysite_missing


def _resp(code: int, text: str = "") -> httpx.Response:
    return httpx.Response(code, text=text, request=httpx.Request("GET", "https://g/x"))


def _status_error(code: int, text: str = "") -> httpx.HTTPStatusError:
    resp = _resp(code, text)
    return httpx.HTTPStatusError("boom", request=resp.request, response=resp)


def test_is_mysite_missing_detects_provisioning_404() -> None:
    body = '{"error":{"code":"ResourceNotFound","message":"User\'s mysite not found."}}'
    assert _is_mysite_missing(_resp(404, body)) is True


def test_is_mysite_missing_ignores_non_404() -> None:
    assert _is_mysite_missing(_resp(403, "mysite")) is False


_TENANT = Microsoft365DestinationConfig(tenant_id="dst-tenant", client_id="c", client_secret="s")
_ENQUEUE_URL = (
    "https://contoso-admin.sharepoint.com/_api/SP.UserProfiles.ProfileLoader"
    ".GetProfileLoader/CreatePersonalSiteEnqueueBulk"
)


class _FakeGC:
    """A destination whose OneDrive answers a mysite-404 to the first
    `fail_times` checks, and whose SharePoint admin site takes a request to
    create one — or, with `refuse`, turns it down with that status."""

    base_url = "https://graph.microsoft.com/v1.0"

    def __init__(self, fail_times: int, refuse: int | None = None) -> None:
        self.fail_times = fail_times
        self.refuse = refuse
        self.checks = 0
        self.requests: list[tuple[str, Any, str]] = []  # (url, body, Authorization)

    def get(self, path: str, **kwargs: object) -> dict[str, str]:
        if path == "/sites/root":
            return {"webUrl": "https://contoso.sharepoint.com"}
        self.checks += 1
        if self.checks <= self.fail_times:
            body = '{"error":{"code":"ResourceNotFound","message":"User\'s mysite not found."}}'
            raise _status_error(404, body)
        return {"id": "drive-id"}

    def token_for(self, scope: str) -> str:
        return f"token for {scope}"

    def post(self, url: str, **kwargs: Any) -> None:
        self.requests.append((url, kwargs["json"], kwargs["headers"]["Authorization"]))
        if self.refuse is not None:
            raise _status_error(
                self.refuse, '{"odata.error":{"message":{"value":"Access denied."}}}'
            )


def _ensure(gc: Any, name: str = "alice@contoso.com") -> None:
    ensure_onedrive(gc, "user-id", name, _TENANT)


@pytest.fixture(autouse=True)
def _no_sleep(monkeypatch: pytest.MonkeyPatch) -> None:
    # Skip the real provisioning waits so tests run instantly.
    monkeypatch.setattr("migrator.microsoft.files.time.sleep", lambda _s: None)


def test_an_existing_onedrive_is_one_request_and_asks_sharepoint_for_nothing() -> None:
    gc = _FakeGC(fail_times=0)
    _ensure(gc)
    assert gc.checks == 1 and gc.requests == []


def test_a_missing_onedrive_is_requested_once_and_then_waited_for() -> None:
    gc = _FakeGC(fail_times=2)  # 404 twice, then online
    _ensure(gc)
    assert gc.checks == 3
    # One request, by sign-in name, with a token whose audience is the admin site.
    assert gc.requests == [(
        _ENQUEUE_URL,
        {"emailIDs": ["alice@contoso.com"]},
        "Bearer token for https://contoso-admin.sharepoint.com/.default",
    )]


def test_a_requested_onedrive_that_is_not_online_in_time_is_for_a_re_run() -> None:
    gc = _FakeGC(fail_times=999)
    with pytest.raises(AccountNotReady) as err:
        _ensure(gc)
    assert gc.checks == len(_PROVISION_WAITS) and len(gc.requests) == 1
    assert err.value.side == "destination"
    assert err.value.brief == (
        "the OneDrive of 'alice@contoso.com' was requested but is not online yet."
    )
    assert err.value.remedy.startswith(
        "Destination tenant dst-tenant (global cloud, https://graph.microsoft.com/v1.0): "
        "SharePoint creates a requested OneDrive in the background"
    )
    assert "Run the files workload again" in err.value.remedy


def test_a_refused_request_still_waits_for_a_onedrive_created_by_other_means() -> None:
    gc = _FakeGC(fail_times=2, refuse=403)
    _ensure(gc)  # e.g. an admin ran Request-SPOPersonalSite a moment ago
    assert gc.checks == 3 and len(gc.requests) == 1  # asked once, not once per check


def test_a_refused_request_says_what_sharepoint_answered_and_what_to_grant() -> None:
    with pytest.raises(AccountNotReady) as err:
        _ensure(_FakeGC(fail_times=999, refuse=403))
    assert err.value.brief == "'alice@contoso.com' has no OneDrive."
    remedy = err.value.remedy
    assert "contoso-admin.sharepoint.com answered 403: Access denied." in remedy
    assert "Sites.FullControl.All and User.ReadWrite.All" in remedy
    assert "certificate sign-in" in remedy
    assert "Request-SPOPersonalSite" in remedy  # the way to do it by hand


@pytest.mark.parametrize("refuse", [None, 403])
def test_the_explanation_is_the_same_for_every_user_so_a_run_gives_it_once(
    refuse: int | None,
) -> None:
    remedies = set()
    for name in ("alice@contoso.com", "bob@contoso.com"):
        with pytest.raises(AccountNotReady) as err:
            _ensure(_FakeGC(fail_times=999, refuse=refuse), name)
        assert name in err.value.brief
        remedies.add(err.value.remedy)
    assert len(remedies) == 1


@pytest.mark.parametrize("refuse", [None, 403])
def test_a_missing_onedrive_points_at_the_shared_mailbox_setting(refuse: int | None) -> None:
    # The usual cause of a OneDrive that never appears is an unflagged shared mailbox.
    with pytest.raises(AccountNotReady, match="mailbox_type: shared"):
        _ensure(_FakeGC(fail_times=999, refuse=refuse))


def test_ensure_onedrive_reraises_unrelated_errors() -> None:
    class _BadGC(_FakeGC):
        def get(self, path: str, **kwargs: object) -> dict[str, str]:
            raise _status_error(403, "Forbidden")

    gc = _BadGC(fail_times=0)
    with pytest.raises(httpx.HTTPStatusError):
        _ensure(gc)
    assert gc.requests == []  # a drive that cannot be read is not a drive to create


class _DriveGC:
    """Fake GraphClient for folder/upload paths: paginated children listing,
    optional 409 on create, and a recording put_raw."""

    def __init__(
        self,
        pages: list[list[dict[str, Any]]],
        post_error: Exception | None = None,
        pages_after_conflict: list[list[dict[str, Any]]] | None = None,
    ) -> None:
        self._pages = pages
        self._post_error = post_error
        self._pages_after_conflict = pages_after_conflict
        self.paginate_calls = 0
        self.post_calls = 0
        self.put_calls: list[tuple[str, bytes]] = []

    def paginate(self, path: str, **kwargs: Any) -> Iterator[list[dict[str, Any]]]:
        self.paginate_calls += 1
        if self.paginate_calls > 1 and self._pages_after_conflict is not None:
            yield from self._pages_after_conflict
        else:
            yield from self._pages

    def post(self, path: str, **kwargs: Any) -> dict[str, Any]:
        self.post_calls += 1
        if self._post_error is not None:
            raise self._post_error
        return {"id": "created-id"}

    def put_raw(self, url: str, data: bytes, **kwargs: Any) -> dict[str, Any]:
        self.put_calls.append((url, data))
        return {"id": "uploaded-id"}


def test_ensure_folder_finds_existing_beyond_first_page_case_insensitive() -> None:
    gc = _DriveGC(
        pages=[
            [{"id": "f1", "name": "Other", "folder": {}}],
            [{"id": "f2", "name": "REPORTS", "folder": {}}],
        ]
    )
    got = ensure_folder(gc, "users/u/drive", "u", None, "Reports")  # type: ignore[arg-type]
    assert got == "f2"
    assert gc.post_calls == 0


def test_ensure_folder_ignores_file_with_same_name() -> None:
    gc = _DriveGC(pages=[[{"id": "x1", "name": "Reports", "file": {}}]])
    got = ensure_folder(gc, "users/u/drive", "u", None, "Reports")  # type: ignore[arg-type]
    assert got == "created-id"
    assert gc.post_calls == 1


def test_ensure_folder_creates_when_absent() -> None:
    gc = _DriveGC(pages=[[]])
    got = ensure_folder(gc, "users/u/drive", "u", "parent1", "New Folder")  # type: ignore[arg-type]
    assert got == "created-id"


def test_ensure_folder_recovers_from_409_by_relisting() -> None:
    gc = _DriveGC(
        pages=[[]],
        post_error=_status_error(409, '{"error":{"code":"nameAlreadyExists"}}'),
        pages_after_conflict=[[{"id": "raced", "name": "Reports", "folder": {}}]],
    )
    got = ensure_folder(gc, "users/u/drive", "u", None, "Reports")  # type: ignore[arg-type]
    assert got == "raced"


def test_ensure_folder_reraises_non_409() -> None:
    gc = _DriveGC(pages=[[]], post_error=_status_error(403, "Forbidden"))
    with pytest.raises(httpx.HTTPStatusError):
        ensure_folder(gc, "users/u/drive", "u", None, "Reports")  # type: ignore[arg-type]


def test_upload_small_file_uses_put() -> None:
    gc = _DriveGC(pages=[[]])
    got = upload_small_file(gc, "users/u/drive", "u", "p1", "a.txt", b"data")  # type: ignore[arg-type]
    assert got == "uploaded-id"
    assert len(gc.put_calls) == 1
    url, data = gc.put_calls[0]
    assert url.endswith("/users/u/drive/items/p1:/a.txt:/content")
    assert data == b"data"


# ── file names in path-based addressing (real client, fake transport) ────────


class _Tokens:
    def get_token(self) -> str:
        return "tok"


def _recording_client(seen: list[httpx.Request]) -> GraphClient:
    def handler(req: httpx.Request) -> httpx.Response:
        seen.append(req)
        if req.url.path.endswith("createUploadSession"):
            return httpx.Response(200, json={"uploadUrl": "https://up.example.com/s1"})
        return httpx.Response(201, json={"id": "new-item"})

    gc = GraphClient(_Tokens())  # type: ignore[arg-type]
    gc._client.close()
    gc._client = httpx.Client(transport=httpx.MockTransport(handler))
    return gc


def test_small_upload_encodes_hash_and_percent_in_the_name() -> None:
    # OneDrive allows "#" and "%" in names (an M365 source passes them through).
    # Unencoded, "#" starts a URL fragment: the request would go to
    # ".../items/p1:/Q3 " and never reach ":/content".
    seen: list[httpx.Request] = []
    gc = _recording_client(seen)
    assert upload_small_file(gc, "users/u/drive", "u", "p1", "Q3 #50%.pdf", b"x") == "new-item"
    assert seen[0].method == "PUT"
    assert seen[0].url.raw_path == b"/v1.0/users/u/drive/items/p1:/Q3%20%2350%25.pdf:/content"
    assert seen[0].url.fragment == ""


def test_large_upload_session_encodes_the_name_too() -> None:
    seen: list[httpx.Request] = []
    gc = _recording_client(seen)
    upload_large_file(gc, "drives/D1", "D1", "p1", "notes #1?.txt", b"x")
    assert seen[0].url.raw_path == (
        b"/v1.0/drives/D1/items/p1:/notes%20%231%3F.txt:/createUploadSession"
    )
    # The chunk goes to the pre-authenticated upload host without a bearer token.
    assert seen[1].url.host == "up.example.com"
    assert "Authorization" not in seen[1].headers
