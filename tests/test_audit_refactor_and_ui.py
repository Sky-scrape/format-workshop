"""全项目审查重构与前后端优化的回归测试。

覆盖本次抽丝重构与缺陷修复的核心契约：
- query_view / details_helper 模块拆分后与原接口及差异计算完全一致；
- docx_fmt.sdt_blocks 与 SDT_MAX_DEPTH 被 parse_docx / render_from_ir 唯一共用；
- citation_ref.gb_sort_key 被 app._gb_sort_key 共用；
- app.setup_logging 对同一日志文件幂等去重，不再重复挂载 handler；
- /job/<id>/details 在阻断校验 400 时标记 submit_blocked=True 与 aria-invalid="true"；
- /workspace /base.html /settings.html /history.html /diff.html /journal_draft.html 修复前端交互与移动端溢出；
- render_audit.py 无 --job 时隐藏 驳回 列头与 <col>，并输出空搜索提示 #noMatch；
- _run_preflight 使用临时 .staging.preflight.* 文件原子替换，失败清理 staging 文件。
"""

import json
import logging
import shutil

import citation_ref
import details_helper
import docx_fmt
import parse_docx
import pytest
import query_view
import render_from_ir
from conftest import RULES, run_tool

import app as app_module


@pytest.fixture()
def client():
    app_module.app.config["TESTING"] = True
    return app_module.app.test_client()


def test_sdt_blocks_shared_between_parser_and_renderer():
    assert parse_docx._sdt_blocks is docx_fmt.sdt_blocks
    assert render_from_ir._sdt_blocks is docx_fmt.sdt_blocks
    assert parse_docx.SDT_MAX_DEPTH == docx_fmt.SDT_MAX_DEPTH == render_from_ir.SDT_MAX_DEPTH


def test_gb_sort_key_delegates_to_citation_ref():
    samples = ["经济研究", "统计研究", "国际金融研究", "Journal of Finance"]
    for s in samples:
        assert app_module._gb_sort_key(s) == citation_ref.gb_sort_key(s)


def test_query_view_diff_rows_consistent():
    ra = json.loads((RULES / "cjyj.json").read_text(encoding="utf-8"))
    rb = json.loads((RULES / "tjyj.json").read_text(encoding="utf-8"))
    rows = query_view.build_diff_rows(ra, rb)
    names = [r["name"] for r in rows]
    assert "纸张" in names and "行距" in names and "表格线宽" in names
    assert len(rows) == 13
    assert any(not r["same"] for r in rows)


def test_setup_logging_deduplicates_same_file_handler(tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "ROOT", tmp_path)
    flask_app = app_module.app
    wz = logging.getLogger("werkzeug")
    before_app = list(flask_app.logger.handlers)
    before_wz = list(wz.handlers)
    try:
        app_module.setup_logging("dedup_test.log")
        app_module.setup_logging("dedup_test.log")
        target = str((tmp_path / "outputs" / "dedup_test.log").resolve())
        app_matches = [h for h in flask_app.logger.handlers if getattr(h, "baseFilename", None) == target]
        wz_matches = [h for h in wz.handlers if getattr(h, "baseFilename", None) == target]
        assert len(app_matches) == 1
        assert len(wz_matches) == 1
    finally:
        for logger, before in ((flask_app.logger, before_app), (wz, before_wz)):
            for h in list(logger.handlers):
                if h not in before:
                    logger.removeHandler(h)
                    h.close()


def test_details_helper_collects_and_checks_oversized():
    rules = json.loads((RULES / "tjyj.json").read_text(encoding="utf-8"))
    data, oversized = details_helper.collect_details_form(
        {"affiliation_zh": "  北京大学  ", "classification": "A" * (details_helper.DETAIL_FIELD_MAX + 1)},
        rules,
    )
    assert data["affiliation_zh"] == "北京大学"
    assert oversized == ["classification"]


def test_run_preflight_stages_and_cleans_up_on_error(tmp_path, monkeypatch):
    d = tmp_path / "job1"
    d.mkdir()
    (d / "manuscript.docx").write_bytes(b"placeholder")
    (d / "preflight.json").write_text('{"old": true}', encoding="utf-8")
    (d / "preflight.html").write_text("old html", encoding="utf-8")

    def boom(_args):
        raise RuntimeError("mock preflight boom")

    monkeypatch.setattr(app_module, "run", boom)
    app_module._run_preflight(d, "tjyj")
    err = json.loads((d / "preflight.json").read_text(encoding="utf-8"))
    assert "error" in err
    assert not (d / "preflight.html").exists()
    assert not list(d.glob(".staging.preflight.*"))


def test_details_400_marks_aria_invalid_fields(tmp_path, monkeypatch, sample_docx, client):
    w = tmp_path / "work"
    w.mkdir()
    monkeypatch.setattr(app_module, "WORK", w)
    d = w / "1234567890ab"
    d.mkdir()
    shutil.copy(sample_docx, d / "manuscript.docx")
    run_tool("parse_docx.py", d / "manuscript.docx", "-o", d / "manuscript.ir.json")
    app_module.write_meta(d, {
        "job": d.name,
        "journal": "tjyj",
        "journal_name": "统计研究",
        "original": "sample.docx",
        "stem": "sample",
        "stage": "details",
    })
    resp = client.post(f"/job/{d.name}/details", data={"journal": "tjyj"})
    assert resp.status_code == 400
    html = resp.get_data(as_text=True)
    assert 'aria-invalid="true"' in html
    assert "is-err" in html


def test_render_audit_standalone_has_matching_columns_and_empty_search_notice(tmp_path):
    audit_json = tmp_path / "demo.audit.json"
    audit_json.write_text(
        json.dumps({
            "source": "demo.docx",
            "target": "统计研究",
            "items": [
                {"id": "t1", "idx": 1, "action": "删去段尾空白", "before": "你好 ", "after": "你好", "note": "N-01"},
            ],
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    out = tmp_path / "audit.html"
    run_tool("render_audit.py", audit_json, "-o", out)
    html = out.read_text(encoding="utf-8")
    assert "<th>驳回</th>" not in html
    assert html.count("<col ") + html.count("<col>") == 4
    assert 'id="noMatch"' in html
    assert 'class="table-wrap"' in html


def test_templates_frontend_fixes_in_place(client):
    ws = client.get("/workspace?journal=tjyj").get_data(as_text=True)
    assert 'id="journalCountText"' in ws
    assert 'id="convertBtnText"' in ws
    assert "fetch('/healthz'" in client.get("/").get_data(as_text=True)
    st = client.get("/settings").get_data(as_text=True)
    body = st.split("</head>", 1)[1]
    assert "<style>" not in body
    hi = client.get("/history").get_data(as_text=True)
    assert 'class="hist-head"' in hi
