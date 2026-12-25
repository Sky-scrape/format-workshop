"""Wave P2-2 测试：多刊一键批量导出 ZIP（隔离渲染、红线完整、原任务零污染）。"""

from __future__ import annotations

import io
import json
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import app as web_app


def _setup_job(tmp_path: Path, job: str = "ba1234567890") -> Path:
    d = tmp_path / job
    d.mkdir(parents=True, exist_ok=True)
    (d / "manuscript.docx").write_bytes(b"fake-docx")
    (d / "manuscript.ir.json").write_text(
        json.dumps({"blocks": [{"idx": 0, "type": "body", "text": "正文段落。"}], "stats": {"body": 1}}, ensure_ascii=False),
        encoding="utf-8",
    )
    (d / "meta.json").write_text(
        json.dumps(
            {
                "job": job,
                "journal": "tjyj",
                "journal_name": "统计研究",
                "original": "论文示例.docx",
                "stem": "论文示例",
                "stage": "details",
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    return d


def test_batch_export_validates_inputs_and_lock(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "ba1234567890"
    _setup_job(tmp_path, job)
    client = web_app.app.test_client()

    # 空期刊列表返回 400
    r_empty = client.post(f"/job/{job}/batch-export", data={})
    assert r_empty.status_code == 400
    assert r_empty.get_json()["ok"] is False

    # 锁被占用返回 409
    lock = web_app.job_lock(job)
    assert lock.acquire(blocking=False)
    try:
        r_busy = client.post(f"/job/{job}/batch-export", data={"journals": ["tjyj"]})
        assert r_busy.status_code == 409
        assert r_busy.get_json()["ok"] is False
    finally:
        lock.release()


def test_batch_export_builds_multi_journal_zip_without_mutating_source_job(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "ba1234567890"
    d = _setup_job(tmp_path, job)
    orig_meta_text = (d / "meta.json").read_text(encoding="utf-8")

    # 跳过缺件阻断与重型 Word 渲染，验证隔离目录编排与 ZIP 打包结构
    monkeypatch.setattr(web_app, "_rows_raw", lambda *a, **kw: [])
    monkeypatch.setattr(web_app, "blocking_missing", lambda *a, **kw: [])

    def fake_stage_render(td, jid, original):
        (td / f"manuscript.{jid}.docx").write_bytes(f"rendered-{jid}".encode("utf-8"))
        (td / "audit.html").write_text(f"<html>audit-{jid}</html>", encoding="utf-8")
        m = web_app.read_meta(td)
        m["docx"] = f"manuscript.{jid}.docx"
        m["stage"] = "rendered"
        web_app.write_meta(td, m)

    monkeypatch.setattr(web_app, "stage_render", fake_stage_render)

    client = web_app.app.test_client()
    r = client.post(f"/job/{job}/batch-export", data={"journals": ["tjyj", "jryj"]})
    assert r.status_code == 200
    assert r.mimetype == "application/zip"

    with zipfile.ZipFile(io.BytesIO(r.data), "r") as zf:
        names = zf.namelist()
        assert any(n.endswith("导出汇总.txt") for n in names)
        assert any("统计研究" in n and n.endswith("署名稿.docx") for n in names)
        assert any("金融研究" in n and n.endswith("署名稿.docx") for n in names)
        summary_name = next(n for n in names if n.endswith("导出汇总.txt"))
        summary = zf.read(summary_name).decode("utf-8")
        assert "[成功] 统计研究" in summary
        assert "[成功] 金融研究" in summary

    # 原任务的 meta.json 字节级未被污染
    assert (d / "meta.json").read_text(encoding="utf-8") == orig_meta_text
