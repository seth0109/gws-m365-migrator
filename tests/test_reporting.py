from __future__ import annotations

from pathlib import Path

from migrator.config import Config
from migrator.reporting import generate_report
from migrator.state.db import init_db, session_scope, upsert_item


def _config(db_path: Path) -> Config:
    return Config.model_validate({
        "state_db": str(db_path),
        "source": {
            "type": "imap",
            "host": "imap.old.com",
        },
        "destination": {
            "type": "microsoft365",
            "tenant_id": "t",
            "client_id": "c",
            "client_secret": "s",
        },
        "users": [{"source_id": "alice@old.com", "dest_id": "alice@new.com"}],
    })


def test_report_includes_namespaced_and_unconfigured_workloads(tmp_path: Path) -> None:
    db = tmp_path / "state.db"
    cfg = _config(db)
    init_db(db)
    with session_scope() as s:
        upsert_item(s, "alice@old.com", "mail", "m1", status="done")
        upsert_item(s, "alice@old.com", "mail", "m2", status="failed", last_error="boom")
        # Tenant-level namespaced workload keyed by a sentinel, not a config user.
        upsert_item(s, "__sharepoint__", "sharepoint_site:siteA", "f1", status="done")
        upsert_item(s, "admin@old.com", "shared_drive:d1", "f2", status="done")

    out = tmp_path / "report.html"
    generate_report(cfg, out)
    html = out.read_text()

    # Namespaced tenant-level workloads are now surfaced.
    assert "sharepoint_site:siteA" in html
    assert "shared_drive:d1" in html
    assert "__sharepoint__" in html
    # Configured per-user standard workloads still appear even with no rows.
    assert "contacts" in html
    assert "calendar" in html
    # Failure detail is reported.
    assert "boom" in html


def test_report_lists_what_was_migrated_with_something_left_out_as_text(tmp_path: Path) -> None:
    db = tmp_path / "state.db"
    cfg = _config(db)
    init_db(db)
    with session_scope() as s:
        upsert_item(s, "alice@old.com", "mail", "m1", dest_id="d1", status="done")
        upsert_item(
            s, "alice@old.com", "mail", "m2", dest_id="d2", status="done",
            last_error="attachment(s) over 3 MB left out: plan.pdf (7.5 MB) "
                       "| subject: <b>Q4</b> & more",
        )

    out = tmp_path / "report.html"
    generate_report(cfg, out)
    html = out.read_text(encoding="utf-8")

    section = html.split("Migrated with something left out")[1]
    assert "<td>m2</td>" in section and "<td>m1</td>" not in section
    assert "plan.pdf (7.5 MB)" in section
    # A subject is whatever the sender typed: it goes into the page as text.
    assert "&lt;b&gt;Q4&lt;/b&gt; &amp; more" in section and "<b>Q4</b>" not in html
    assert html.count("<td class='done'>2</td>") == 1  # and it still counts as done
    # Nothing of it is in a OneDrive.
    assert "<td>m2</td>" not in html.split("Attachments in OneDrive instead")[1]


def test_report_lists_attachments_kept_in_onedrive_apart_from_what_is_missing(
    tmp_path: Path,
) -> None:
    db = tmp_path / "state.db"
    cfg = _config(db)
    init_db(db)
    folder = "Migrated mail attachments/2026/2026-11-02 <i>Q4</i>"
    saved = f"attachment(s) over 3 MB saved to OneDrive folder '{folder}': b.pdf (7.8 MB)"
    left_out = "attachment(s) over 3 MB left out: a.pdf (7.5 MB)"
    with session_scope() as s:
        upsert_item(s, "alice@old.com", "mail", "m1", dest_id="d1", status="done", last_error=saved)
        upsert_item(
            s, "alice@old.com", "mail", "m2", dest_id="d2", status="done",
            last_error=f"{left_out}; {saved}",
        )
        upsert_item(
            s, "alice@old.com", "mail", "m3", dest_id="d3", status="done", last_error=left_out
        )

    out = tmp_path / "report.html"
    generate_report(cfg, out)
    html = out.read_text(encoding="utf-8")
    missing, kept = html.split("Migrated with something left out")[1].split(
        "Attachments in OneDrive instead"
    )
    # Saved is not missing; a message with some of each is in both lists.
    assert "<td>m1</td>" not in missing and "<td>m2</td>" in missing and "<td>m3</td>" in missing
    assert "<td>m1</td>" in kept and "<td>m2</td>" in kept and "<td>m3</td>" not in kept
    assert "2026-11-02 &lt;i&gt;Q4&lt;/i&gt;" in kept and "<i>Q4</i>" not in html
