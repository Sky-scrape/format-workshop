"""桌面壳一屏呈现（body.has-statusbar）契约测试。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import app as web_app


def test_base_early_desktop_class_and_shell_ready_contract():
    client = web_app.app.test_client()
    r = client.get("/workspace")
    assert r.status_code == 200
    html = r.get_data(as_text=True)

    # 早挂标记防止 exe 内切页先闪滚动条再收起，且仅由 __paper_desktop 触发
    assert "__paper_desktop" in html
    assert "sessionStorage.getItem('__paper_desktop')==='1'" in html
    assert "sessionStorage.setItem('__paper_desktop','1')" in html
    # 原有契约完整保留
    assert "window.__shellReady = true" in html
    assert "has-statusbar" in html


def test_app_css_scopes_onepage_locking_under_has_statusbar():
    css = (ROOT / "static" / "css" / "app.css").read_text(encoding="utf-8")

    # 锁定外层视口仅在桌面壳生效
    assert "html:has(body.has-statusbar)" in css
    assert "body.has-statusbar{height:100vh;overflow:hidden}" in css
    assert "body.has-statusbar .main-content{flex:1 1 auto;min-height:0;overflow:hidden" in css
    # 覆盖 workspace / home 原 min-height: 600px/650px，避免 980x640/1280x800 冒整页滚动条
    assert "body.has-statusbar .home-shell,\nbody.has-statusbar .workspace-shell{height:100%;min-height:0;overflow:hidden}" in css
    # 主要业务页全部纳入一屏壳
    for sel in (
        "body.has-statusbar .result-shell",
        "body.has-statusbar .fill-shell",
        "body.has-statusbar .hist-shell",
        "body.has-statusbar .rules-shell",
        "body.has-statusbar .diff-shell",
        "body.has-statusbar .set-shell",
        "body.has-statusbar .query-shell",
        "body.has-statusbar .mx-shell",
        "body.has-statusbar .nj-shell",
        "body.has-statusbar .dr-shell",
    ):
        assert sel in css, f"缺少桌面一屏样式：{sel}"


def test_result_page_respects_has_statusbar_in_fit_and_keeps_contracts(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "1234abcd5678"
    d = tmp_path / job
    d.mkdir()
    (d / "manuscript.tjyj.docx").write_bytes(b"fake")
    (d / "triage.html").write_text("<html><body>triage</body></html>", encoding="utf-8")
    (d / "audit.html").write_text("<html><body>audit</body></html>", encoding="utf-8")
    (d / "manuscript.tjyj.audit.json").write_text(
        json.dumps(
            {
                "items": [
                    {
                        "id": "r1",
                        "action": "标题重新编号",
                        "kind": "change",
                        "before": "1. 引言",
                        "after": "一、引言",
                        "changed": True,
                    }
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
                "audit_total": 1,
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    client = web_app.app.test_client()
    r = client.get(f"/result/{job}")
    assert r.status_code == 200
    html = r.get_data(as_text=True)

    # JS fit() 在桌面壳下不撑高 iframe，普通浏览器模式仍保持原行为
    assert "document.body.classList.contains('has-statusbar')){f.style.height='100%';return;}" in html
    assert "result-dl" in html
    assert "result-tools-bar" in html
    assert "result-aux-fold" in html
    # 核心契约完整保留
    assert 'id="triagePane"' in html
    assert 'id="auditPane"' in html
    assert 'id="auditNativePane"' in html
    assert 'id="auditNativeSearch"' in html
    assert 'id="retryForm"' in html
    assert 'id="visualPreviewBtn"' in html
    assert f'href="/job/{job}/details"' in html


def test_details_page_has_scrollable_body_and_pinned_submit(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "fedcba987654"
    d = tmp_path / job
    d.mkdir()
    (d / "manuscript.docx").write_bytes(b"fake")
    (d / "manuscript.ir.json").write_text(json.dumps({"blocks": []}), encoding="utf-8")
    web_app.write_meta(
        d,
        {
            "job": job,
            "journal": "tjyj",
            "journal_name": "统计研究",
            "original": "demo.docx",
            "stem": "demo",
            "stage": "details",
        },
    )

    client = web_app.app.test_client()
    r = client.get(f"/job/{job}/details")
    assert r.status_code == 200
    html = r.get_data(as_text=True)
    assert 'class="details-scroll"' in html
    assert 'class="sticky-submit"' in html
    assert "开始排版" in html


def test_all_primary_desktop_pages_return_200():
    client = web_app.app.test_client()
    for path in (
        "/",
        "/workspace",
        "/history",
        "/journals",
        "/settings",
        "/query",
        "/triage-matrix",
        "/journals/new",
    ):
        r = client.get(path)
        assert r.status_code == 200, f"{path} 返回 {r.status_code}"
