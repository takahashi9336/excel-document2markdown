"""API and workflow tests for the local offline FastAPI workbench UI."""

from __future__ import annotations

import io
import shutil
import threading
import time
import zipfile
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from excel_doc2md.stage3_reconstruct import runner as stage3_runner
from excel_doc2md.stage3_reconstruct.providers import LLMProvider, LLMResponse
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

    # Secondary options are folded away and labels avoid CLI jargon
    assert r_index.text.count('class="advanced-settings"') == 4
    assert "--clean" not in r_index.text
    assert "プロンプトだけ出す（外部送信なし）" in r_index.text

    assets = {}
    for asset in ("/static/styles.css", "/static/md_preview.js", "/static/app.js"):
        r_asset = client.get(asset)
        assert r_asset.status_code == 200, asset
        assets[asset] = r_asset.text

    # Stage 1 classifications are shown in plain Japanese, not raw enum values
    assert "文章・表が中心" in assets["/static/app.js"]
    assert "右をすべて外す" not in assets["/static/app.js"]
    assert "ブック（選択不可）" in assets["/static/app.js"]
    # The clean-output toggle stays visible, outside the folded settings
    folded = "".join(
        part.split("</details>")[0]
        for part in r_index.text.split('class="advanced-settings"')[1:]
    )
    assert "-clean" not in folded
    assert r_index.text.count("前回の出力を消してから実行") == 3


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

    # 3. Inspect run detail & update Stage 1 sheet selection (deselecting 画面遷移図)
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


class _FakeProvider(LLMProvider):
    provider_name = "fake"
    model_name = "fake-model"

    def __init__(self) -> None:
        self.fail = False
        self.gate = threading.Event()
        self.gate.set()

    def generate(self, system_prompt, user_prompt, *, max_output_tokens, temperature):
        assert self.gate.wait(10)
        if self.fail:
            raise ValueError("connection refused")
        return LLMResponse(content="# generated", model=self.model_name)


@pytest.fixture
def stage2_run(dummy_suite, tmp_path: Path, monkeypatch):
    """A UI client with Stage 1-2 done and Stage 3 wired to an in-memory fake LLM."""
    in_dir = tmp_path / "input" / "demo"
    in_dir.mkdir(parents=True)
    shutil.copy2(dummy_suite.main_xlsx, in_dir / "spec.xlsx")
    fake = _FakeProvider()
    monkeypatch.setattr(stage3_runner, "create_provider", lambda *a, **k: fake)
    client = TestClient(
        create_app(
            config_overrides={
                "paths": {
                    "input_dir": (tmp_path / "input").as_posix(),
                    "output_dir": (tmp_path / "output").as_posix(),
                },
                "stage3": {"retry_max_attempts": 1},
            }
        )
    )
    job = client.post("/api/runs/stage1", json={"project": "demo"}).json()
    _wait_job(client, job["job_id"])
    base = f"/api/runs/demo/{job['run_id']}"
    _wait_job(client, client.post(f"{base}/stage2", json={}).json()["job_id"])
    book = client.get(base).json()["stage2_books"][0]
    return client, base, book, fake


def _run_stage3(client: TestClient, base: str, **body) -> dict:
    res = client.post(f"{base}/stage3", json={"mode": "openai_compatible", **body})
    assert res.status_code == 200, res.text
    return _wait_job(client, res.json()["job_id"])


def test_stage4_requires_generated_markdown(stage2_run) -> None:
    client, base, _book, _fake = stage2_run
    _run_stage3(client, base, mode="export_only")

    res = client.post(f"{base}/stage4", json={})
    assert res.status_code == 409
    assert "export_only" in res.json()["detail"]

    _run_stage3(client, base)
    assert client.post(f"{base}/stage4", json={}).status_code == 200


def test_running_job_blocks_other_stages_and_saves(stage2_run) -> None:
    client, base, book, fake = stage2_run
    _run_stage3(client, base)
    fake.gate.clear()
    job = client.post(f"{base}/stage3", json={"mode": "openai_compatible"}).json()
    try:
        for stage in ("stage2", "stage3", "stage4"):
            res = client.post(f"{base}/{stage}", json={})
            assert res.status_code == 409, stage
            assert "STAGE3" in res.json()["detail"]
        save = {
            "book_slug": book["book_slug"],
            "sheet_slug": book["sheets"][0]["sheet_slug"],
            "content": "x",
        }
        assert client.put(f"{base}/stage3/sheet", json=save).status_code == 409
    finally:
        fake.gate.set()
    _wait_job(client, job["job_id"])
    assert client.post(f"{base}/stage4", json={}).status_code == 200


def test_stage3_job_reports_sheet_failures(stage2_run) -> None:
    client, base, _book, fake = stage2_run
    fake.fail = True
    result = _run_stage3(client, base)["result"]
    assert result["failed"] == result["total"] > 0
    assert len(result["errors"]) == result["failed"]
    assert "connection refused" in result["errors"][0]["error"]


def test_stage3_rerun_protects_manual_edits(stage2_run) -> None:
    client, base, book, _fake = stage2_run
    _run_stage3(client, base)
    edited, other = book["sheets"][:2]
    ref = {"book_slug": book["book_slug"], "sheet_slug": edited["sheet_slug"]}

    def content() -> str:
        return client.get(f"{base}/stage3/sheet", params=ref).json()["content"]

    res = client.put(f"{base}/stage3/sheet", json={**ref, "content": "HAND\n"})
    assert res.status_code == 200

    # Blocked whenever the edited file would be rewritten or wiped
    for body in ({"mode": "openai_compatible"}, {"mode": "export_only", "clean": True}):
        res = client.post(f"{base}/stage3", json=body)
        assert res.status_code == 409, body
        assert res.json()["detail"]["code"] == "manual_edits_exist"
        assert res.json()["detail"]["sheets"] == [edited["sheet_name"]]
    assert content() == "HAND\n"

    # Runs that leave the edited file alone go through without asking
    _run_stage3(client, base, mode="export_only")
    _run_stage3(client, base, sheet_filter=other["sheet_slug"])
    assert content() == "HAND\n"

    # An explicit overwrite regenerates it, after which it is no longer a manual edit
    _run_stage3(client, base, overwrite_edited=True)
    assert content() == "# generated\n"
    _run_stage3(client, base)
