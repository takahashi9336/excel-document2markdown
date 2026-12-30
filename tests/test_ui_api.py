"""API and workflow tests for the local offline FastAPI workbench UI."""

from __future__ import annotations

import io
import time
import zipfile
from pathlib import Path

from fastapi.testclient import TestClient

from excel_doc2md.ui import create_app


def _wait_job(client: TestClient, job_id: str, timeout: float = 15.0) -> dict:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        res = client.get(f"/api/jobs/{job_id}")
        assert res.status_code == 200
        data = res.json()
        if data["status"] in {"completed", "failed"}:
            return data
        time.sleep(0.05)
    raise TimeoutError(f"Job {job_id} did not finish within {timeout}s")


def test_ui_static_assets_and_overview(tmp_path: Path) -> None:
    app = create_app(
        config_overrides={
            "paths": {
                "input_dir": (tmp_path / "input").as_posix(),
                "output_dir": (tmp_path / "output").as_posix(),
            }
        }
    )
    client = TestClient(app)

    r_index = client.get("/")
    assert r_index.status_code == 200
    assert "excel-document2markdown" in r_index.text

    for asset in ("/static/styles.css", "/static/md_preview.js", "/static/app.js"):
        r_asset = client.get(asset)
        assert r_asset.status_code == 200, asset

    r_ov = client.get("/api/overview")
    assert r_ov.status_code == 200
    ov = r_ov.json()
    assert ov["projects"] == []
    assert ov["runs"] == []


def test_ui_full_four_stage_workbench_workflow(dummy_suite, tmp_path: Path) -> None:
    in_root = tmp_path / "input"
    out_root = tmp_path / "output"
    app = create_app(
        config_overrides={
            "paths": {
                "input_dir": in_root.as_posix(),
                "output_dir": out_root.as_posix(),
            }
        }
    )
    client = TestClient(app)

    # 1. Upload dummy workbook + verify lock file & unsupported extension are safely skipped
    main_bytes = dummy_suite.main_xlsx.read_bytes()
    r_up = client.post(
        "/api/projects/demo_ui/upload",
        files=[
            ("files", ("01_sample_system_spec.xlsx", main_bytes, "application/octet-stream")),
            ("files", ("~$temp_lock.xlsx", b"LOCK", "application/octet-stream")),
            ("files", ("evil.exe", b"MZ", "application/octet-stream")),
        ],
    )
    assert r_up.status_code == 200, r_up.text
    up_data = r_up.json()
    assert up_data["project"] == "demo_ui"
    assert up_data["saved"] == ["01_sample_system_spec.xlsx"]
    assert len(up_data["skipped"]) == 2

    # 2. Trigger Stage 1 job and wait for completion
    r_s1 = client.post(
        "/api/runs/stage1",
        json={"project": "demo_ui", "convert_legacy": False, "snapshot_input": False},
    )
    assert r_s1.status_code == 200, r_s1.text
    job1 = _wait_job(client, r_s1.json()["job_id"])
    assert job1["status"] == "completed", job1
    run_id = job1["run_id"]

    # 3. Inspect run detail & update Stage 1 sheet selection (simulating "右を除外" on 画面遷移図)
    r_detail = client.get(f"/api/runs/demo_ui/{run_id}")
    assert r_detail.status_code == 200
    inv = r_detail.json()["inventory"]
    wb = inv["workbooks"][0]
    diagram_sheet = next(s for s in wb["sheets"] if s["sheet_name"] == "画面遷移図")
    assert diagram_sheet["selected"] is True

    r_sel = client.put(
        f"/api/runs/demo_ui/{run_id}/stage1/selection",
        json={
            "updates": [
                {
                    "book_id": wb["book_id"],
                    "sheet_index": diagram_sheet["sheet_index"],
                    "selected": False,
                }
            ]
        },
    )
    assert r_sel.status_code == 200
    assert r_sel.json()["changed"] == 1

    # 4. Trigger Stage 2 with extract_comments=False (verifying UI toggle works!)
    r_s2 = client.post(
        f"/api/runs/demo_ui/{run_id}/stage2",
        json={"extract_comments": False, "exclude_strikethrough": True, "extract_images": True},
    )
    assert r_s2.status_code == 200
    job2 = _wait_job(client, r_s2.json()["job_id"])
    assert job2["status"] == "completed", job2

    # Verify 画面遷移図 was excluded by selection edit and comments were omitted
    detail2 = client.get(f"/api/runs/demo_ui/{run_id}").json()
    s2_sheets = detail2["stage2_books"][0]["sheets"]
    sheet_names = [s["sheet_name"] for s in s2_sheets]
    assert "画面遷移図" not in sheet_names
    assert "画面詳細仕様_受注登録" in sheet_names

    hybrid_s2 = next(s for s in s2_sheets if s["sheet_name"] == "画面詳細仕様_受注登録")
    r_html = client.get(
        f"/api/runs/demo_ui/{run_id}/stage2/sheet",
        params={"book_slug": wb["book_slug"], "sheet_slug": hybrid_s2["sheet_slug"]},
    )
    assert r_html.status_code == 200
    html_payload = r_html.json()
    assert '<aside class="comments"' not in html_payload["html"]
    assert "03_画面詳細仕様_受注登録_img01.png" in html_payload["html"]

    # Verify embedded image asset serves as valid PNG
    r_img = client.get(
        f"/api/runs/demo_ui/{run_id}/assets/{wb['book_slug']}/assets/03_画面詳細仕様_受注登録_img01.png"
    )
    assert r_img.status_code == 200
    assert r_img.content.startswith(b"\x89PNG")

    # 5. Trigger Stage 3 (export_only) and verify prompt dump viewing
    r_s3 = client.post(
        f"/api/runs/demo_ui/{run_id}/stage3",
        json={"mode": "export_only"},
    )
    assert r_s3.status_code == 200
    job3 = _wait_job(client, r_s3.json()["job_id"])
    assert job3["status"] == "completed", job3

    r_prompt = client.get(
        f"/api/runs/demo_ui/{run_id}/stage3/sheet",
        params={
            "book_slug": wb["book_slug"],
            "sheet_slug": hybrid_s2["sheet_slug"],
            "kind": "prompt",
        },
    )
    assert r_prompt.status_code == 200
    assert "# System Prompt" in r_prompt.json()["content"]

    # 6. Save manually edited Markdown via PUT /stage3/sheet & download ZIP export
    edited_md = (
        "---\nbook: 01_sample_system_spec.xlsx\n---\n\n"
        "# 画面詳細仕様_受注登録\n\n"
        "SCR_ORD_010 /api/v1/orders ERR-404\n"
        "![図](./assets/03_画面詳細仕様_受注登録_img01.png)\n"
    )
    r_save = client.put(
        f"/api/runs/demo_ui/{run_id}/stage3/sheet",
        json={
            "book_slug": wb["book_slug"],
            "sheet_slug": hybrid_s2["sheet_slug"],
            "content": edited_md,
        },
    )
    assert r_save.status_code == 200
    assert r_save.json()["saved"] is True

    r_read_md = client.get(
        f"/api/runs/demo_ui/{run_id}/stage3/sheet",
        params={
            "book_slug": wb["book_slug"],
            "sheet_slug": hybrid_s2["sheet_slug"],
            "kind": "markdown",
        },
    )
    assert r_read_md.status_code == 200
    assert r_read_md.json()["content"] == edited_md
    assert "03_画面詳細仕様_受注登録_img01.png" in r_read_md.json()["assets"]

    # 7. Trigger Stage 4 verification & verify ZIP export includes markdown + audit_report.md
    r_s4 = client.post(f"/api/runs/demo_ui/{run_id}/stage4", json={})
    assert r_s4.status_code == 200
    job4 = _wait_job(client, r_s4.json()["job_id"])
    assert job4["status"] == "completed", job4

    r_zip = client.get(f"/api/runs/demo_ui/{run_id}/stage3/export.zip")
    assert r_zip.status_code == 200
    with zipfile.ZipFile(io.BytesIO(r_zip.content), "r") as zf:
        names = set(zf.namelist())
        assert f"{wb['book_slug']}/{hybrid_s2['sheet_slug']}.md" in names
        assert "audit_report.md" in names

    # 8. Security check: path traversal is rejected
    r_bad = client.get(
        f"/api/runs/demo_ui/{run_id}/stage3/sheet",
        params={"book_slug": "../../etc", "sheet_slug": "passwd", "kind": "markdown"},
    )
    assert r_bad.status_code == 400
