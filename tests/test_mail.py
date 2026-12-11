"""Tests for MIME line-ending normalization in the mail writer.

Graph's MIME importer rejects bare-LF line endings with an opaque 400
UnableToDeserializePostBody; Gmail raw and Python's email re-serialization both
emit bare LF, so _post_mime must send CRLF.
"""
from __future__ import annotations

import base64

import httpx
import pytest

from migrator.microsoft.mail import _normalize_crlf, import_mime_message


def test_bare_lf_becomes_crlf() -> None:
    assert _normalize_crlf(b"From: a\nTo: b\n\nbody\n") == b"From: a\r\nTo: b\r\n\r\nbody\r\n"


def test_existing_crlf_is_idempotent() -> None:
    crlf = b"From: a\r\nTo: b\r\n\r\nbody\r\n"
    assert _normalize_crlf(crlf) == crlf
    assert _normalize_crlf(_normalize_crlf(crlf)) == crlf


def test_lone_cr_becomes_crlf() -> None:
    assert _normalize_crlf(b"a\rb") == b"a\r\nb"


def test_mixed_endings_normalize() -> None:
    assert _normalize_crlf(b"a\r\nb\nc\rd") == b"a\r\nb\r\nc\r\nd"


class _CapturingGC:
    def __init__(self) -> None:
        self.sent_content: str | None = None
        self.sent_headers: dict[str, str] | None = None

    def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
        self.sent_content = kwargs.get("content")  # type: ignore[assignment]
        self.sent_headers = kwargs.get("headers")  # type: ignore[assignment]
        return {"id": "msg-1"}


def test_import_mime_message_sends_crlf_normalized_body() -> None:
    gc = _CapturingGC()
    dest_id = import_mime_message(gc, "user-id", "inbox", b"From: a\nSubject: hi\n\nbody\n")  # type: ignore[arg-type]

    assert dest_id == "msg-1"
    assert gc.sent_headers == {"Content-Type": "text/plain"}
    decoded = base64.b64decode(gc.sent_content or "")
    assert b"\n" not in decoded.replace(b"\r\n", b"")  # no bare LF remains
    assert decoded == b"From: a\r\nSubject: hi\r\n\r\nbody\r\n"


def test_import_mime_message_rejects_empty_body() -> None:
    gc = _CapturingGC()
    with pytest.raises(ValueError, match="empty MIME body"):
        import_mime_message(gc, "user-id", "inbox", b"")  # type: ignore[arg-type]


def _deserialize_400() -> httpx.HTTPStatusError:
    body = '{"error":{"code":"UnableToDeserializePostBody","message":"were unable to..."}}'
    resp = httpx.Response(400, text=body, request=httpx.Request("POST", "https://g/x"))
    return httpx.HTTPStatusError("boom", request=resp.request, response=resp)


class _FlakyGC:
    """Raises a deserialize-400 for the first `fail_first` posts, then succeeds."""

    def __init__(self, fail_first: int) -> None:
        self.fail_first = fail_first
        self.calls = 0
        self.posted: list[str] = []

    def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
        self.calls += 1
        self.posted.append(kwargs.get("content"))  # type: ignore[arg-type]
        if self.calls <= self.fail_first:
            raise _deserialize_400()
        return {"id": f"msg-{self.calls}"}


def test_fallback_retries_with_cleaned_mime(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(
        "migrator.microsoft.mail._cleaned_mime", lambda _raw: b"CLEANED\r\n\r\nbody\r\n"
    )
    gc = _FlakyGC(fail_first=1)  # original 400s, cleaned retry succeeds
    dest = import_mime_message(gc, "u", "inbox", b"From: a\nSubject: hi\n\nbody\n")  # type: ignore[arg-type]
    assert dest == "msg-2"
    assert gc.calls == 2
    assert base64.b64decode(gc.posted[1]) == b"CLEANED\r\n\r\nbody\r\n"


def test_falls_back_to_json_when_cleanup_unavailable(monkeypatch: pytest.MonkeyPatch) -> None:
    # Cleanup can't help (returns None) -> JSON create is the last resort.
    monkeypatch.setattr("migrator.microsoft.mail._cleaned_mime", lambda _raw: None)
    monkeypatch.setattr(
        "migrator.microsoft.mail._import_via_json", lambda _gc, _u, _f, _raw, **_kw: "json-id"
    )
    gc = _FlakyGC(fail_first=1)
    dest = import_mime_message(gc, "u", "inbox", b"From: a\nSubject: hi\n\nbody\n")  # type: ignore[arg-type]
    assert dest == "json-id"
    assert gc.calls == 1  # only the original MIME post was attempted on gc


def test_falls_back_to_json_when_cleaned_also_rejected(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(
        "migrator.microsoft.mail._cleaned_mime", lambda _raw: b"CLEANED\r\n\r\nbody\r\n"
    )
    monkeypatch.setattr(
        "migrator.microsoft.mail._import_via_json", lambda _gc, _u, _f, _raw, **_kw: "json-id"
    )
    gc = _FlakyGC(fail_first=2)  # both original and cleaned 400
    dest = import_mime_message(gc, "u", "inbox", b"From: a\nSubject: hi\n\nbody\n")  # type: ignore[arg-type]
    assert dest == "json-id"
    assert gc.calls == 2  # original + cleaned, then JSON (mocked)


def test_non_deserialize_400_propagates_without_fallback() -> None:
    class _GC:
        def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
            resp = httpx.Response(
                400, text='{"error":{"code":"InvalidRequest"}}',
                request=httpx.Request("POST", "https://g/x"),
            )
            raise httpx.HTTPStatusError("boom", request=resp.request, response=resp)

    with pytest.raises(httpx.HTTPStatusError):
        import_mime_message(_GC(), "u", "inbox", b"From: a\n\nbody\n")  # type: ignore[arg-type]


def test_header_line_stats_finds_longest_lines() -> None:
    from migrator.microsoft.mail import _header_line_stats

    raw = (
        b"From: a@x.com\r\n"
        b"DKIM-Signature: " + b"A" * 3000 + b"\r\n"
        b"Subject: hi\r\n"
        b"\r\n"
        b"body\r\n"
    )
    stats = _header_line_stats(raw)
    assert stats[0][0] == "DKIM-Signature"
    assert stats[0][1] > 998


def test_header_line_stats_counts_folded_continuation() -> None:
    from migrator.microsoft.mail import _header_line_stats

    raw = (
        b"References: <a>\r\n " + b"B" * 2000 + b"\r\n"
        b"Subject: hi\r\n\r\nbody\r\n"
    )
    stats = dict(_header_line_stats(raw))
    assert stats["References"] > 1998


def test_maybe_dump_rejected_writes_file(tmp_path, monkeypatch: pytest.MonkeyPatch) -> None:
    import migrator.microsoft.mail as mailmod

    monkeypatch.setenv("MIGRATOR_DUMP_REJECTED_MIME", str(tmp_path))
    monkeypatch.setattr(mailmod, "_dump_count", 0)
    mailmod._maybe_dump_rejected(b"From: a\r\n\r\nbody\r\n")
    dumps = list(tmp_path.glob("rejected_mime_*.eml"))
    assert len(dumps) == 1
    assert dumps[0].read_bytes() == b"From: a\r\n\r\nbody\r\n"


def test_maybe_dump_rejected_noop_without_env(tmp_path, monkeypatch: pytest.MonkeyPatch) -> None:
    import migrator.microsoft.mail as mailmod

    monkeypatch.delenv("MIGRATOR_DUMP_REJECTED_MIME", raising=False)
    monkeypatch.setattr(mailmod, "_dump_count", 0)
    mailmod._maybe_dump_rejected(b"From: a\r\n\r\nbody\r\n")
    assert list(tmp_path.iterdir()) == []


def test_cleaned_mime_strips_trace_headers() -> None:
    from migrator.microsoft.mail import _cleaned_mime

    raw = (
        b"Received: by 10.0.0.1 with very long trace data\r\n"
        b"DKIM-Signature: a=rsa; b=AAAABBBBCCCC\r\n"
        b"From: alice@x.com\r\n"
        b"To: bob@y.com\r\n"
        b"Subject: hi\r\n"
        b"\r\n"
        b"body\r\n"
    )
    cleaned = _cleaned_mime(raw)
    assert cleaned is not None
    assert b"Received:" not in cleaned
    assert b"DKIM-Signature:" not in cleaned
    assert b"From: alice@x.com" in cleaned
    assert b"Subject: hi" in cleaned
    assert b"body" in cleaned


def test_import_via_json_builds_message() -> None:
    from email.message import EmailMessage

    from migrator.microsoft.mail import _import_via_json

    m = EmailMessage()
    m["Subject"] = "Hello"
    m["From"] = "Alice <alice@x.com>"
    m["To"] = "Bob <bob@y.com>, carol@z.com"
    m["Cc"] = "dan@w.com"
    m["Date"] = "Tue, 09 Dec 2025 13:42:55 -0800"
    m["Message-ID"] = "<abc123@x.com>"
    m.set_content("plain body")
    m.add_alternative("<p>html body</p>", subtype="html")
    m.add_attachment(b"FILEDATA", maintype="application", subtype="octet-stream", filename="f.bin")

    class _JsonGC:
        def __init__(self) -> None:
            self.json: dict[str, object] | None = None

        def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
            self.json = kwargs.get("json")  # type: ignore[assignment]
            return {"id": "j1"}

    gc = _JsonGC()
    dest = _import_via_json(gc, "u", "inbox", m.as_bytes())  # type: ignore[arg-type]
    assert dest == "j1"
    gm = gc.json
    assert gm is not None
    assert gm["subject"] == "Hello"
    assert gm["body"]["contentType"] == "html"  # type: ignore[index]
    assert "html body" in gm["body"]["content"]  # type: ignore[index]
    assert len(gm["toRecipients"]) == 2  # type: ignore[arg-type]
    assert len(gm["ccRecipients"]) == 1  # type: ignore[arg-type]
    # fidelity fields
    assert gm["from"]["emailAddress"]["address"] == "alice@x.com"  # type: ignore[index]
    assert gm["internetMessageId"] == "<abc123@x.com>"
    # dates travel as MAPI extended properties (UTC), not JSON date fields
    assert "sentDateTime" not in gm
    props = {p["id"]: p["value"] for p in gm["singleValueExtendedProperties"]}  # type: ignore[union-attr, index]
    assert props["Integer 0x0E07"] == "1"  # non-draft, read
    assert props["SystemTime 0x0039"] == "2025-12-09T21:42:55Z"  # -0800 folded into UTC
    assert props["SystemTime 0x0E06"] == "2025-12-09T21:42:55Z"
    assert "Subject: Hello" in props["String 0x007D"]  # original header block
    attachments = gm["attachments"]  # type: ignore[index]
    assert len(attachments) == 1
    assert attachments[0]["name"] == "f.bin"
    assert base64.b64decode(attachments[0]["contentBytes"]) == b"FILEDATA"


def test_import_via_json_retries_minimal_when_fidelity_rejected() -> None:
    from email.message import EmailMessage

    from migrator.microsoft.mail import _import_via_json

    m = EmailMessage()
    m["Subject"] = "Hi"
    m["From"] = "ext@sender.com"
    m["To"] = "owner@dest.com"
    m["Date"] = "Tue, 09 Dec 2025 13:42:55 -0800"
    m.set_content("body")

    class _PickyGC:
        """Rejects the first (fidelity) create with a 400, accepts the minimal one."""

        def __init__(self) -> None:
            self.bodies: list[dict[str, object]] = []

        def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
            body = kwargs.get("json")
            self.bodies.append(body)  # type: ignore[arg-type]
            if "from" in body:  # type: ignore[operator]
                resp = httpx.Response(
                    400, text='{"error":{"code":"ErrorInvalidProperty"}}',
                    request=httpx.Request("POST", "https://g/x"),
                )
                raise httpx.HTTPStatusError("boom", request=resp.request, response=resp)
            return {"id": "minimal-1"}

    gc = _PickyGC()
    dest = _import_via_json(gc, "u", "inbox", m.as_bytes())  # type: ignore[arg-type]
    assert dest == "minimal-1"
    assert len(gc.bodies) == 2
    assert "from" in gc.bodies[0]
    assert "from" not in gc.bodies[1]
    # the reduced retry keeps the create-time flags/dates (the whole point of
    # the JSON path) and drops only the risky fidelity extras
    reduced_props = {p["id"] for p in gc.bodies[1]["singleValueExtendedProperties"]}  # type: ignore[index, union-attr]
    assert "Integer 0x0E07" in reduced_props
    assert "String 0x007D" not in reduced_props


class _RecordingGC:
    def __init__(self) -> None:
        self.posts: list[tuple[str, dict[str, object]]] = []

    def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
        self.posts.append((path, kwargs))
        return {"id": f"id-{len(self.posts)}"}


def _simple_mime(unread_marker: str = "body") -> bytes:
    from email.message import EmailMessage

    m = EmailMessage()
    m["Subject"] = "S"
    m["From"] = "a@x.com"
    m["To"] = "b@y.com"
    m["Date"] = "Tue, 09 Dec 2025 13:42:55 +0000"
    m.set_content(unread_marker)
    return m.as_bytes()


def test_import_json_message_unread_and_categories() -> None:
    from migrator.microsoft.mail import import_json_message

    gc = _RecordingGC()
    import_json_message(
        gc, "u", "inbox", _simple_mime(),  # type: ignore[arg-type]
        is_read=False, categories=["Migrated", "ProjectX"],
    )
    _, kwargs = gc.posts[0]
    gm = kwargs["json"]
    assert gm["isRead"] is False  # type: ignore[index]
    assert gm["categories"] == ["Migrated", "ProjectX"]  # type: ignore[index]
    props = {p["id"]: p["value"] for p in gm["singleValueExtendedProperties"]}  # type: ignore[index]
    assert props["Integer 0x0E07"] == "0"  # unread, still non-draft
    assert "flag" not in gm  # not starred -> no follow-up flag


def test_import_json_message_flagged_sets_followup_flag() -> None:
    from migrator.microsoft.mail import import_json_message

    gc = _RecordingGC()
    import_json_message(gc, "u", "inbox", _simple_mime(), is_flagged=True)  # type: ignore[arg-type]
    gm = gc.posts[0][1]["json"]
    assert gm["flag"] == {"flagStatus": "flagged"}  # type: ignore[index]


def test_patch_message_flags_includes_flag_and_categories() -> None:
    from migrator.microsoft.mail import patch_message_flags

    class _PatchGC:
        def __init__(self) -> None:
            self.body: dict[str, object] | None = None

        def patch(self, path: str, user_key: str | None = None, **kwargs: object) -> None:
            self.body = kwargs.get("json")  # type: ignore[assignment]

    gc = _PatchGC()
    patch_message_flags(gc, "u", "m1", is_read=False, categories=["Important"], is_flagged=True)  # type: ignore[arg-type]
    assert gc.body == {
        "isRead": False,
        "categories": ["Important"],
        "flag": {"flagStatus": "flagged"},
    }


def test_import_json_message_large_attachments_added_after_create(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from email.message import EmailMessage

    from migrator.microsoft.mail import import_json_message

    monkeypatch.setattr("migrator.microsoft.mail._MAX_INLINE_ATTACH_TOTAL", 4)
    m = EmailMessage()
    m["Subject"] = "S"
    m["To"] = "b@y.com"
    m.set_content("body")
    m.add_attachment(b"BIGDATA", maintype="application", subtype="octet-stream", filename="f.bin")

    gc = _RecordingGC()
    dest = import_json_message(gc, "u", "inbox", m.as_bytes())  # type: ignore[arg-type]
    assert dest == "id-1"
    create_path, create_kwargs = gc.posts[0]
    assert "attachments" not in create_kwargs["json"]  # type: ignore[operator]
    attach_path, attach_kwargs = gc.posts[1]
    assert attach_path == "/users/u/messages/id-1/attachments"
    assert base64.b64decode(attach_kwargs["json"]["contentBytes"]) == b"BIGDATA"  # type: ignore[index]


def test_import_message_dispatches_on_mode() -> None:
    from migrator.microsoft.mail import import_message

    json_gc = _RecordingGC()
    import_message(json_gc, "u", "inbox", _simple_mime(), mode="json")  # type: ignore[arg-type]
    assert "json" in json_gc.posts[0][1]

    mime_gc = _RecordingGC()
    import_message(mime_gc, "u", "inbox", _simple_mime(), mode="mime")  # type: ignore[arg-type]
    assert "content" in mime_gc.posts[0][1]  # raw base64 MIME post


def test_received_date_preferred_over_date_header() -> None:
    from email import message_from_bytes, policy

    from migrator.microsoft.mail import _extended_properties

    raw = (
        b"Received: from mx.example (mx.example) by mail.example; "
        b"Wed, 10 Dec 2025 08:00:00 +0000\r\n"
        b"From: a@x.com\r\n"
        b"Date: Tue, 09 Dec 2025 13:42:55 +0000\r\n"
        b"Subject: hi\r\n\r\nbody\r\n"
    )
    msg = message_from_bytes(raw, policy=policy.default)
    props = {p["id"]: p["value"] for p in _extended_properties(
        msg, raw, is_read=True, include_headers=False
    )}
    assert props["SystemTime 0x0039"] == "2025-12-09T13:42:55Z"  # sent = Date header
    assert props["SystemTime 0x0E06"] == "2025-12-10T08:00:00Z"  # received = Received hop


# ── attached emails (message/rfc822) ─────────────────────────────────────────


def _forward_with_attached_message() -> bytes:
    from email.message import EmailMessage

    inner = EmailMessage()
    inner["From"] = "ceo@corp.example"
    inner["Subject"] = "CONFIDENTIAL plan"
    inner.set_content("Inner body: do not forward.")

    outer = EmailMessage()
    outer["From"] = "me@corp.example"
    outer["Subject"] = "FYI"
    outer.set_content("Outer body: see attached.")
    outer.add_attachment(inner, filename="original.eml")  # message/rfc822, attachment
    return outer.as_bytes()


def test_json_body_keeps_attached_message_as_eml() -> None:
    import email
    from email import policy

    from migrator.microsoft.mail import _graph_body_and_attachments

    msg = email.message_from_bytes(_forward_with_attached_message(), policy=policy.default)
    body, attachments = _graph_body_and_attachments(msg)
    # The inner body must not be spliced into ours...
    assert body["content"].strip() == "Outer body: see attached."
    # ...it travels as an .eml file attachment instead.
    assert [a["name"] for a in attachments] == ["original.eml"]
    assert attachments[0]["contentType"] == "message/rfc822"
    eml = base64.b64decode(attachments[0]["contentBytes"])
    assert b"CONFIDENTIAL plan" in eml and b"do not forward" in eml


def test_split_large_attachments_extracts_attached_message_whole() -> None:
    from migrator.microsoft.mail import _split_large_attachments

    stripped, attachments = _split_large_attachments(_forward_with_attached_message())
    assert [(name, ctype) for name, ctype, _ in attachments] == [("original.eml", "message/rfc822")]
    assert b"CONFIDENTIAL plan" not in stripped
    assert b"Outer body" in stripped


def test_split_large_attachments_leaves_inline_forward_alone() -> None:
    from email.message import EmailMessage

    from migrator.microsoft.mail import _split_large_attachments

    inner = EmailMessage()
    inner["Subject"] = "quoted"
    inner.set_content("inner")
    outer = EmailMessage()
    outer["Subject"] = "Fwd"
    outer.set_content("outer")
    outer.add_attachment(inner, disposition="inline")  # inline forward, not an attachment

    stripped, attachments = _split_large_attachments(outer.as_bytes())
    assert attachments == []
    assert b"inner" in stripped  # kept in place, not descended into


# ── attachments the destination cannot take; nothing incomplete left behind ──
#
# Graph has no `attachment: createUploadSession` in the US Government clouds
# (405 "The OData request is not supported."), and the single POST stops at
# 3 MB: a larger attachment cannot be put on a message there. What the import
# may never do is create the message, fail on the attachment and walk away —
# the job records that as a failed item with no destination id, and every later
# pass imports the message again next to the incomplete copy.

_GLOBAL = "https://graph.microsoft.com/v1.0"
_GCC_HIGH = "https://graph.microsoft.us/v1.0"
_3MB = 3 * 1024 * 1024
_CREATE = "/users/u/mailFolders/inbox/messages"
_ATTACH = "/users/u/messages/id-1/attachments"


def _status(code: int) -> httpx.HTTPStatusError:
    req = httpx.Request("POST", "https://graph.example/x")
    return httpx.HTTPStatusError("boom", request=req, response=httpx.Response(code, request=req))


class _MailboxGC:
    """A destination mailbox in the cloud `base_url` names. `refuse` maps the
    ordinal of a POST to what it raises; `delete_error` makes every DELETE fail."""

    def __init__(self, base_url: str = _GLOBAL) -> None:
        self.base_url = base_url
        self.posts: list[tuple[str, dict[str, object]]] = []
        self.puts: list[int] = []
        self.deleted: list[str] = []
        self.refuse: dict[int, Exception] = {}
        self.delete_error: Exception | None = None

    def post(self, path: str, user_key: str | None = None, **kwargs: object) -> dict[str, str]:
        self.posts.append((path, kwargs))
        if (exc := self.refuse.get(len(self.posts))) is not None:
            raise exc
        if path.endswith("/createUploadSession"):
            return {"uploadUrl": "https://upload.example/session"}
        return {"id": f"id-{len(self.posts)}"}

    def put_raw(self, url: str, data: bytes, user_key: str | None = None, **kw: object) -> None:
        self.puts.append(len(data))

    def delete(self, path: str, user_key: str | None = None, **kwargs: object) -> None:
        if self.delete_error is not None:
            raise self.delete_error
        self.deleted.append(path)

    def paths(self) -> list[str]:
        return [path for path, _ in self.posts]


def _with_attachments(*files: tuple[str, int]) -> bytes:
    from email.message import EmailMessage

    m = EmailMessage()
    m["Subject"] = "Drawings"
    m["From"] = "a@x.com"
    m["To"] = "b@y.com"
    m["Date"] = "Tue, 09 Dec 2025 13:42:55 +0000"
    m.set_content("see attached")
    for name, size in files:
        m.add_attachment(b"x" * size, maintype="application", subtype="pdf", filename=name)
    return m.as_bytes()


@pytest.mark.parametrize(
    ("base_url", "offered"),
    [
        (_GLOBAL, True),
        ("https://microsoftgraph.chinacloudapi.cn/v1.0", True),
        (_GCC_HIGH, False),
        ("https://dod-graph.microsoft.us/v1.0", False),
    ],
)
def test_upload_sessions_are_offered_everywhere_but_the_us_government_clouds(
    base_url: str, offered: bool
) -> None:
    from migrator.microsoft.mail import upload_sessions_offered

    assert upload_sessions_offered(_MailboxGC(base_url)) is offered  # type: ignore[arg-type]


def test_gcc_high_gets_a_note_in_place_of_an_attachment_over_3_mb() -> None:
    from migrator.microsoft.mail import OmittedAttachment, import_json_message

    gc = _MailboxGC(_GCC_HIGH)
    omitted: list[OmittedAttachment] = []
    dest = import_json_message(
        gc, "u", "inbox",  # type: ignore[arg-type]
        _with_attachments(("plan.pdf", _3MB + 1), ("memo.pdf", 10)), omitted=omitted,
    )

    assert dest == "id-1"
    # Decided before the create, so the upload session is never asked for — and
    # with the note in its place everything fits the one request.
    assert gc.paths() == [_CREATE] and gc.puts == [] and gc.deleted == []
    sent = {a["name"]: a for a in gc.posts[0][1]["json"]["attachments"]}  # type: ignore[index]
    assert set(sent) == {"plan.pdf (not migrated).txt", "memo.pdf"}
    assert base64.b64decode(sent["memo.pdf"]["contentBytes"]) == b"x" * 10
    note = sent["plan.pdf (not migrated).txt"]
    assert note["contentType"] == "text/plain"
    text = base64.b64decode(note["contentBytes"]).decode("ascii")
    assert "File: plan.pdf" in text and "Size: 3.0 MB" in text and "application/pdf" in text
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1)]
    assert str(omitted[0]) == "plan.pdf (3.0 MB)"


def test_an_attachment_of_exactly_3_mb_still_goes_in_a_single_post() -> None:
    from migrator.microsoft.mail import OmittedAttachment, import_json_message

    gc = _MailboxGC(_GCC_HIGH)
    omitted: list[OmittedAttachment] = []
    import_json_message(
        gc, "u", "inbox", _with_attachments(("plan.pdf", _3MB)), omitted=omitted  # type: ignore[arg-type]
    )
    assert gc.paths() == [_CREATE, _ATTACH] and omitted == []
    assert len(base64.b64decode(gc.posts[1][1]["json"]["contentBytes"])) == _3MB  # type: ignore[index]


def test_an_inline_image_over_3_mb_becomes_a_plain_note_with_its_name_intact() -> None:
    from email.message import EmailMessage

    from migrator.microsoft.mail import import_json_message

    m = EmailMessage()
    m["Subject"] = "Foto"
    m["To"] = "b@y.com"
    m.set_content("<p><img src='cid:img1'></p>", subtype="html")
    m.add_related(
        b"x" * (_3MB + 1), maintype="image", subtype="jpeg", cid="<img1>", filename="Größe.jpg"
    )

    gc = _MailboxGC(_GCC_HIGH)
    import_json_message(gc, "u", "inbox", m.as_bytes())  # type: ignore[arg-type]
    (note,) = gc.posts[0][1]["json"]["attachments"]  # type: ignore[index]
    assert note["name"] == "Größe.jpg (not migrated).txt"
    assert "isInline" not in note and "contentId" not in note  # nothing the body could show
    raw = base64.b64decode(note["contentBytes"])
    assert raw.startswith(b"\xef\xbb\xbf")  # says "UTF-8" to whatever opens it
    assert "File: Größe.jpg" in raw.decode("utf-8-sig")


def test_fail_policy_refuses_before_anything_is_created() -> None:
    from migrator.microsoft.mail import AttachmentTooLarge, import_json_message

    gc = _MailboxGC(_GCC_HIGH)
    with pytest.raises(AttachmentTooLarge, match=r"'plan\.pdf' \(3\.0 MB\).*oversize_attachments"):
        import_json_message(
            gc, "u", "inbox",  # type: ignore[arg-type]
            _with_attachments(("memo.pdf", 10), ("plan.pdf", _3MB + 1)), oversize="fail",
        )
    assert gc.posts == [] and gc.deleted == []


@pytest.mark.parametrize("oversize", ["placeholder", "fail"])
def test_where_sessions_exist_a_large_attachment_is_uploaded_whatever_the_policy(
    oversize: str,
) -> None:
    from migrator.microsoft.mail import OmittedAttachment, import_json_message

    gc = _MailboxGC(_GLOBAL)
    omitted: list[OmittedAttachment] = []
    import_json_message(
        gc, "u", "inbox", _with_attachments(("plan.pdf", _3MB + 1)),  # type: ignore[arg-type]
        oversize=oversize, omitted=omitted,
    )
    assert gc.paths() == [_CREATE, f"{_ATTACH}/createUploadSession"]
    assert sum(gc.puts) == _3MB + 1
    assert omitted == [] and gc.deleted == []


def test_a_failed_attachment_takes_the_created_message_with_it(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from migrator.microsoft.mail import import_json_message

    monkeypatch.setattr("migrator.microsoft.mail._MAX_INLINE_ATTACH_TOTAL", 4)
    gc = _MailboxGC()
    gc.refuse = {3: RuntimeError("connection lost")}  # create, a.pdf, then b.pdf fails
    with pytest.raises(RuntimeError, match="connection lost"):
        import_json_message(
            gc, "u", "inbox", _with_attachments(("a.pdf", 10), ("b.pdf", 10))  # type: ignore[arg-type]
        )
    # The copy holding a.pdf only is gone: the item fails with nothing behind it.
    assert gc.deleted == ["/users/u/messages/id-1"]


def test_a_copy_that_cannot_be_removed_is_reported_with_its_id(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from migrator.microsoft.mail import IncompleteImport, import_json_message

    monkeypatch.setattr("migrator.microsoft.mail._MAX_INLINE_ATTACH_TOTAL", 4)
    gc = _MailboxGC()
    gc.refuse = {2: RuntimeError("connection lost")}
    gc.delete_error = RuntimeError("still down")
    with pytest.raises(IncompleteImport) as info:
        import_json_message(gc, "u", "inbox", _with_attachments(("a.pdf", 10)))  # type: ignore[arg-type]
    assert info.value.dest_id == "id-1"  # what the job has to remember
    assert "connection lost" in str(info.value) and "still down" in str(info.value)


def test_a_405_from_a_cloud_not_known_to_lack_sessions_gets_the_same_answer() -> None:
    from migrator.microsoft.mail import (
        AttachmentTooLarge,
        OmittedAttachment,
        import_json_message,
    )

    raw = _with_attachments(("plan.pdf", _3MB + 1))
    gc = _MailboxGC(_GLOBAL)
    gc.refuse = {2: _status(405)}  # the answer GCC High gives to createUploadSession
    omitted: list[OmittedAttachment] = []
    import_json_message(gc, "u", "inbox", raw, omitted=omitted)  # type: ignore[arg-type]
    assert gc.paths() == [_CREATE, f"{_ATTACH}/createUploadSession", _ATTACH]
    assert gc.posts[2][1]["json"]["name"] == "plan.pdf (not migrated).txt"  # type: ignore[index]
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1)] and gc.deleted == []

    # Under "fail" the message exists by the time the cloud says no: it goes again.
    gc = _MailboxGC(_GLOBAL)
    gc.refuse = {2: _status(405)}
    with pytest.raises(AttachmentTooLarge):
        import_json_message(gc, "u", "inbox", raw, oversize="fail")  # type: ignore[arg-type]
    assert gc.deleted == ["/users/u/messages/id-1"]

    # Any other refusal of the session is an error like any other: no note.
    gc = _MailboxGC(_GLOBAL)
    gc.refuse = {2: _status(403)}
    with pytest.raises(httpx.HTTPStatusError):
        import_json_message(gc, "u", "inbox", raw)  # type: ignore[arg-type]
    assert gc.paths() == [_CREATE, f"{_ATTACH}/createUploadSession"]
    assert gc.deleted == ["/users/u/messages/id-1"]


def test_mime_mode_follows_the_same_rules() -> None:
    from migrator.microsoft.mail import AttachmentTooLarge, OmittedAttachment

    raw = _with_attachments(("plan.pdf", _3MB + 1), ("memo.pdf", 10))

    gc = _MailboxGC(_GCC_HIGH)
    omitted: list[OmittedAttachment] = []
    assert import_mime_message(gc, "u", "inbox", raw, omitted=omitted) == "id-1"  # type: ignore[arg-type]
    assert gc.paths() == [_CREATE, _ATTACH, _ATTACH]
    assert [kw["json"]["name"] for _, kw in gc.posts[1:]] == [  # type: ignore[index]
        "plan.pdf (not migrated).txt", "memo.pdf",
    ]
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1)]

    gc = _MailboxGC(_GCC_HIGH)
    with pytest.raises(AttachmentTooLarge):
        import_mime_message(gc, "u", "inbox", raw, oversize="fail")  # type: ignore[arg-type]
    assert gc.posts == []

    gc = _MailboxGC(_GLOBAL)
    gc.refuse = {2: RuntimeError("connection lost")}  # the session for plan.pdf
    with pytest.raises(RuntimeError, match="connection lost"):
        import_mime_message(gc, "u", "inbox", raw)  # type: ignore[arg-type]
    assert gc.deleted == ["/users/u/messages/id-1"]


_KEPT_IN = "Migrated mail attachments/2025/2025-12-09 Drawings"


def test_an_attachment_that_was_kept_elsewhere_gets_a_note_saying_where() -> None:
    from migrator.microsoft.mail import OmittedAttachment, import_json_message

    handed: list[tuple[str, str, int]] = []

    def keep(name: str, content_type: str, data: bytes) -> str:
        handed.append((name, content_type, len(data)))
        return _KEPT_IN

    gc = _MailboxGC(_GCC_HIGH)
    omitted: list[OmittedAttachment] = []
    import_json_message(
        gc, "u", "inbox",  # type: ignore[arg-type]
        _with_attachments(("plan.pdf", _3MB + 1), ("memo.pdf", 10)), omitted=omitted, keep=keep,
    )
    # Only what the mailbox cannot take is handed over, with its content.
    assert handed == [("plan.pdf", "application/pdf", _3MB + 1)]
    assert gc.paths() == [_CREATE]
    sent = {a["name"]: a for a in gc.posts[0][1]["json"]["attachments"]}  # type: ignore[index]
    assert set(sent) == {"plan.pdf (in OneDrive).txt", "memo.pdf"}
    text = base64.b64decode(sent["plan.pdf (in OneDrive).txt"]["contentBytes"]).decode("ascii")
    assert "saved to your OneDrive" in text and _KEPT_IN in text
    assert "File: plan.pdf" in text and "Size: 3.0 MB" in text
    assert "was not copied" not in text
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1, _KEPT_IN)]
    assert str(omitted[0]) == "plan.pdf (3.0 MB)"


@pytest.mark.parametrize("outcome", [None, RuntimeError("drive offline")])
def test_an_attachment_that_could_not_be_kept_is_left_out_not_a_failed_import(
    outcome: Exception | None, caplog: pytest.LogCaptureFixture
) -> None:
    from migrator.microsoft.mail import OmittedAttachment, import_json_message

    def keep(name: str, content_type: str, data: bytes) -> str | None:
        if outcome is not None:
            raise outcome
        return None

    gc = _MailboxGC(_GCC_HIGH)
    omitted: list[OmittedAttachment] = []
    with caplog.at_level("WARNING"):
        dest = import_json_message(
            gc, "u", "inbox",  # type: ignore[arg-type]
            _with_attachments(("plan.pdf", _3MB + 1)), omitted=omitted, keep=keep,
        )
    assert dest == "id-1" and gc.deleted == []
    (note,) = gc.posts[0][1]["json"]["attachments"]  # type: ignore[index]
    assert note["name"] == "plan.pdf (not migrated).txt"
    assert "was not copied" in base64.b64decode(note["contentBytes"]).decode("ascii")
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1)]
    assert ("drive offline" in caplog.text) is (outcome is not None)


def test_fail_policy_hands_nothing_over() -> None:
    from migrator.microsoft.mail import AttachmentTooLarge, import_json_message

    def keep(name: str, content_type: str, data: bytes) -> str:
        raise AssertionError("asked to keep an attachment of a message that is not migrated")

    gc = _MailboxGC(_GCC_HIGH)
    with pytest.raises(AttachmentTooLarge):
        import_json_message(
            gc, "u", "inbox",  # type: ignore[arg-type]
            _with_attachments(("plan.pdf", _3MB + 1)), oversize="fail", keep=keep,
        )
    assert gc.posts == []


def test_a_405_at_runtime_hands_the_attachment_over_and_keeps_the_message() -> None:
    from migrator.microsoft.mail import OmittedAttachment, import_json_message

    gc = _MailboxGC(_GLOBAL)
    gc.refuse = {2: _status(405)}  # the upload session, after the message was created
    omitted: list[OmittedAttachment] = []
    import_json_message(
        gc, "u", "inbox",  # type: ignore[arg-type]
        _with_attachments(("plan.pdf", _3MB + 1)), omitted=omitted,
        keep=lambda name, content_type, data: _KEPT_IN,
    )
    assert gc.paths() == [_CREATE, f"{_ATTACH}/createUploadSession", _ATTACH]
    assert gc.posts[2][1]["json"]["name"] == "plan.pdf (in OneDrive).txt"  # type: ignore[index]
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1, _KEPT_IN)] and gc.deleted == []


def test_a_mime_import_that_is_retried_lists_what_it_left_out_once() -> None:
    from migrator.microsoft.mail import OmittedAttachment

    # A trace header, so that the retry has something to strip.
    raw = b"Received: from a by b; Tue, 09 Dec 2025 13:42:55 +0000\r\n" + _with_attachments(
        ("plan.pdf", _3MB + 1)
    )
    req = httpx.Request("POST", "https://graph.example/x")
    cannot_parse = httpx.HTTPStatusError(
        "boom", request=req,
        response=httpx.Response(400, request=req, text="UnableToDeserializePostBody"),
    )
    gc = _MailboxGC(_GCC_HIGH)
    gc.refuse = {1: cannot_parse}  # Graph rejects the raw MIME; the cleaned one goes in
    omitted: list[OmittedAttachment] = []
    import_mime_message(gc, "u", "inbox", raw, omitted=omitted)  # type: ignore[arg-type]
    assert gc.paths() == [_CREATE, _CREATE, "/users/u/messages/id-2/attachments"]
    assert omitted == [OmittedAttachment("plan.pdf", _3MB + 1)]


def test_the_attachments_over_the_limit_are_the_ones_an_import_replaces() -> None:
    from email.message import EmailMessage

    from migrator.microsoft.mail import attachments_over_limit

    inner = EmailMessage()
    inner["Subject"] = "Forwarded"
    inner.set_content("x" * (_3MB + 5))
    m = EmailMessage()
    m["Subject"] = "Drawings"
    m.set_content("see attached")
    m.add_attachment(b"a" * (_3MB + 1), maintype="application", subtype="pdf", filename="a.pdf")
    m.add_attachment(b"b" * _3MB, maintype="application", subtype="pdf", filename="fits.pdf")
    m.add_attachment(inner, filename="forwarded.eml")
    found = attachments_over_limit(m.as_bytes().replace(b"\r\n", b"\n"))
    assert [(name, kind) for name, kind, _ in found] == [
        ("a.pdf", "application/pdf"), ("forwarded.eml", "message/rfc822"),
    ]
    assert found[0][2] == b"a" * (_3MB + 1)
    assert attachments_over_limit(_with_attachments(("memo.pdf", 10))) == []


@pytest.mark.parametrize("size", range(7))
def test_b64_size_is_the_decoded_length(size: int) -> None:
    from migrator.microsoft.mail import _b64_size

    assert _b64_size(base64.b64encode(b"x" * size).decode()) == size


def test_discarding_a_message_that_is_already_gone_is_not_an_error() -> None:
    from migrator.microsoft.mail import discard_message

    gc = _MailboxGC()
    gc.delete_error = _status(404)
    discard_message(gc, "u", "m1")  # type: ignore[arg-type]
    gc.delete_error = _status(503)
    with pytest.raises(httpx.HTTPStatusError):
        discard_message(gc, "u", "m1")  # type: ignore[arg-type]


def test_the_cleanup_as_it_goes_over_the_wire_in_gcc_high(
    monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    from migrator.microsoft.graph_client import GraphClient
    from migrator.microsoft.mail import import_json_message

    class _Tokens:
        def get_token(self) -> str:
            return "tok"

    seen: list[httpx.Request] = []

    def handler(req: httpx.Request) -> httpx.Response:
        seen.append(req)
        if req.method == "DELETE":
            return httpx.Response(204)
        if req.url.path.endswith("/attachments"):
            return httpx.Response(413, json={"error": {"code": "RequestEntityTooLarge"}})
        return httpx.Response(201, json={"id": "M1"})

    monkeypatch.setattr("migrator.microsoft.mail._MAX_INLINE_ATTACH_TOTAL", 4)
    gc = GraphClient(
        _Tokens(), base_url=_GCC_HIGH,  # type: ignore[arg-type]
        global_limiter_name="test_mail_unthrottled",
    )
    gc._client.close()
    gc._client = httpx.Client(transport=httpx.MockTransport(handler))

    with pytest.raises(httpx.HTTPStatusError):
        import_json_message(
            gc, "D-UID", "inbox", _with_attachments(("plan.pdf", _3MB + 1), ("memo.pdf", 10))
        )
    assert [(r.method, r.url.path) for r in seen] == [
        ("POST", "/v1.0/users/D-UID/mailFolders/inbox/messages"),
        ("POST", "/v1.0/users/D-UID/messages/M1/attachments"),  # the note, refused
        ("DELETE", "/v1.0/users/D-UID/messages/M1"),
    ]
    assert all(r.url.host == "graph.microsoft.us" for r in seen)
    assert seen[-1].headers["Authorization"] == "Bearer tok"
