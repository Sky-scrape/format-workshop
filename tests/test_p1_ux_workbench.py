"""Wave P1-1 测试：深色模式、Ctrl+K 快速跳转命令面板与结果页原生可筛选审计速览。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import app as web_app


def test_dark_mode_and_command_palette_wired_in_base_and_css():
    css = (ROOT / "static" / "css" / "app.css").read_text(encoding="utf-8")
    assert ':root[data-theme="dark"]' in css
    assert ".cmd-dialog" in css
    assert ".audit-native" in css

    client = web_app.app.test_client()
    r = client.get("/workspace")
    assert r.status_code == 200
    html = r.get_data(as_text=True)
    assert 'id="themeToggleBtn"' in html
    assert 'id="cmdDialog"' in html
    assert 'id="cmdOpenBtn"' in html
    assert "atelier_theme" in html
    assert "Ctrl+K" in html


def test_result_page_renders_native_filterable_audit_pane(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "abc987def654"
    d = tmp_path / job
    d.mkdir()
    (d / "manuscript.tjyj.docx").write_bytes(b"fake-docx")
    (d / "triage.html").write_text("<html><body>triage</body></html>", encoding="utf-8")
    (d / "audit.html").write_text("<html><body>audit</body></html>", encoding="utf-8")
    (d / "manuscript.tjyj.audit.json").write_text(
        json.dumps(
            {
                "items": [
                    {
                        "action": "标题编号归一",
                        "kind": "change",
                        "before": "1. 引言",
                        "after": "一、引言",
                        "target": "heading1",
                    },
                    {
                        "action": "正文段距统一",
                        "kind": "change",
                        "before": "段前 12pt",
                        "after": "段前 0pt",
                        "target": "body",
                    },
                ]
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (d / "meta.json").write_text(
        json.dumps(
            {
                "job": job,
                "journal": "tjyj",
                "journal_name": "统计研究",
                "original": "demo.docx",
                "stem": "demo",
                "docx": "manuscript.tjyj.docx",
                "stage": "rendered",
                "audit_total": 2,
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    client = web_app.app.test_client()
    r = client.get(f"/result/{job}")
    assert r.status_code == 200
    html = r.get_data(as_text=True)
    assert 'id="auditNativePane"' in html
    assert 'id="auditNativeSearch"' in html
    assert "标题编号归一" in html
    assert "1. 引言" in html and "一、引言" in html
    assert "正文段距统一" in html
    # 原有 iframe 报告标签页继续保留，零破坏
    assert 'id="triagePane"' in html
    assert 'id="auditPane"' in html
