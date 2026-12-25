"""PM P0–P2 全量产品优化与扩展的端到端回归测试。

覆盖范围：
- P0: 一键打包 ZIP 导出、桌面目录导出桥接、桌面右键复制白名单、真实阶段进度 API、
      统一导航与确认弹窗基础设施、元数据纠偏字段、sticky-submit 与渐进折叠
- P1: 任务置顶（免 24h TTL 清理）+ 历史排序、期刊库搜索过滤与规则集导入/导出（强制进草稿审核）、
      diff 页一键换刊重排、作者档案逐项编辑/删除
- P2: 正文双盲匿名化泄露风险扫描（只读不改字）、多刊预体检矩阵 /triage-matrix、
      本机排版视觉抽检 API 与路径守卫
"""

import io
import json
import os
import sys
import time
import types
import zipfile
from pathlib import Path

import app
import desktop
import visual_preview
from tools import compliance_report, details_helper, render_compliance


def _make_job(tmp_path, monkeypatch, job_id="abcdef123456", jid="cjyj"):
    work = tmp_path / "work"
    work.mkdir(exist_ok=True)
    monkeypatch.setattr(app, "WORK", work)
    d = work / job_id
    d.mkdir(parents=True, exist_ok=True)
    docx_name = f"manuscript.{jid}.docx"
    anon_name = f"manuscript.{jid}.anon.docx"
    meta = {
        "job": job_id,
        "journal": jid,
        "journal_name": "经济研究",
        "original": "样本论文.docx",
        "stem": "样本论文",
        "docx": docx_name,
        "docx_anon": anon_name,
        "title": "数字经济与企业创新",
        "authors": "张三，李四",
        "keywords": "数字经济；企业创新",
        "stage": "done",
    }
    (d / "meta.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
    (d / docx_name).write_bytes(b"PK\x03\x04named-docx-bytes")
    (d / anon_name).write_bytes(b"PK\x03\x04anon-docx-bytes")
    (d / "triage.html").write_text("<html>triage</html>", encoding="utf-8")
    (d / "audit.html").write_text("<html>audit</html>", encoding="utf-8")
    (d / "preflight.html").write_text("<html>preflight</html>", encoding="utf-8")
    return d


# ── P0: 一键打包导出 ZIP ─────────────────────────────────────────────

def test_download_bundle_zip_contains_all_deliverables(tmp_path, monkeypatch):
    _make_job(tmp_path, monkeypatch)
    client = app.app.test_client()
    r = client.get("/job/abcdef123456/download/bundle")
    assert r.status_code == 200
    assert r.mimetype == "application/zip"
    with zipfile.ZipFile(io.BytesIO(r.data), "r") as zf:
        names = zf.namelist()
    assert len(names) == 5
    joined = "\n".join(names)
    assert "匿名稿.docx" in joined
    assert "署名稿.docx" in joined
    assert "投稿体检" in joined
    assert "审计报告" in joined
    assert "版式体检" in joined


def test_download_bundle_404_when_no_files(tmp_path, monkeypatch):
    work = tmp_path / "work"
    work.mkdir()
    monkeypatch.setattr(app, "WORK", work)
    d = work / "empty0000001"
    d.mkdir()
    (d / "meta.json").write_text(
        json.dumps({"job": "empty0000001", "journal": "ej"}), encoding="utf-8"
    )
    client = app.app.test_client()
    r = client.get("/job/empty0000001/download/bundle")
    assert r.status_code == 404


# ── P0: 真实阶段进度 API ─────────────────────────────────────────────

def test_progress_api_lifecycle():
    token = "test_prog_tok_001"
    app.set_progress(token, "正在解析稿件结构…", step="parse", done=False)
    client = app.app.test_client()
    r = client.get(f"/api/progress/{token}")
    assert r.status_code == 200
    data = r.get_json()
    assert data["label"] == "正在解析稿件结构…"
    assert data["step"] == "parse"
    assert data["done"] is False

    app.set_progress(token, "完成", step="done", done=True)
    r2 = client.get(f"/api/progress/{token}")
    assert r2.get_json()["done"] is True

    r3 = client.get("/api/progress/nonexistent_token_xyz")
    assert r3.status_code == 200
    assert r3.get_json()["label"] == ""


# ── P1: 任务置顶与 24h TTL 豁免 ────────────────────────────────────

def test_job_pin_exempts_from_ttl_sweep_and_sorts_first(tmp_path, monkeypatch):
    d_pin = _make_job(tmp_path, monkeypatch, job_id="aaaa11112222")
    d_old = _make_job(tmp_path, monkeypatch, job_id="bbbb33334444")

    client = app.app.test_client()
    r = client.post("/job/aaaa11112222/pin")
    assert r.status_code == 302
    assert app.read_meta(d_pin).get("pinned") is True

    # 将两个目录都拨到 48 小时前，超过默认 24h JOB_TTL
    expired = time.time() - app.JOB_TTL - 3600
    os.utime(d_pin, (expired, expired))
    os.utime(d_old, (expired, expired))

    app.sweep()
    assert d_pin.exists(), "已置顶任务不应被 sweep 清理"
    assert not d_old.exists(), "未置顶过期任务应被 sweep 清理"
    assert app.job_dir("aaaa11112222") == d_pin

    # 历史列表展示置顶标记
    hist = client.get("/history").get_data(as_text=True)
    assert "置顶" in hist
    assert "取消置顶" in hist

    # 再次点击取消置顶
    client.post("/job/aaaa11112222/pin")
    assert app.read_meta(d_pin).get("pinned") is False


# ── P1: 作者档案逐项编辑与删除 ───────────────────────────────────────

def test_author_profile_field_update_and_delete(tmp_path, monkeypatch):
    prof_path = tmp_path / "profile.json"
    ap = app.author_profile
    monkeypatch.setattr(ap, "PROFILE_PATH", prof_path)
    ap.set_enabled(True)
    ap.update_field("author_name", "王五")
    ap.update_field("affiliation", "清华大学经管学院")

    loaded = ap.load()
    assert loaded["fields"]["author_name"] == "王五"
    assert loaded["fields"]["affiliation"] == "清华大学经管学院"

    client = app.app.test_client()
    r = client.post("/settings/profile", data={
        "action": "update_field", "field_key": "author_name", "field_value": "赵六"
    })
    assert r.status_code == 302
    assert ap.load()["fields"]["author_name"] == "赵六"

    r2 = client.post("/settings/profile", data={
        "action": "delete_field", "field_key": "affiliation"
    })
    assert r2.status_code == 302
    assert "affiliation" not in ap.load()["fields"]


# ── P1: 规则集导出与导入（强制进草稿审核） ───────────────────────────

def test_journal_export_and_import_lands_in_draft(tmp_path, monkeypatch):
    draft_dir = tmp_path / "drafts"
    draft_dir.mkdir()
    monkeypatch.setattr(app, "DRAFT_DIR", draft_dir)

    client = app.app.test_client()
    # 导出内置期刊（财经研究 cjyj，公开示例刊）
    r_exp = client.get("/journal/cjyj/export")
    assert r_exp.status_code == 200
    exported = json.loads(r_exp.data.decode("utf-8"))
    assert "journal" in exported and exported["journal"]["id"] == "cjyj"

    # 修改 ID 后导入，应落入 draft_dir，不直接进正式库
    exported["journal"]["id"] = "custom_test_j"
    exported["journal"]["name"] = "测试导入期刊"
    payload = json.dumps(exported, ensure_ascii=False).encode("utf-8")
    r_imp = client.post(
        "/journals/import",
        data={"file": (io.BytesIO(payload), "custom_test_j.json")},
        content_type="multipart/form-data",
    )
    assert r_imp.status_code == 302
    assert "/journals/draft/custom_test_j" in r_imp.headers["Location"]
    assert (draft_dir / "custom_test_j" / "draft.json").exists()
    assert (draft_dir / "custom_test_j" / "report.json").exists()

    # 非法 JSON 应安全拒绝返回 400
    r_bad = client.post(
        "/journals/import",
        data={"file": (io.BytesIO(b"{not-json"), "bad.json")},
        content_type="multipart/form-data",
    )
    assert r_bad.status_code == 400


# ── P2: 正文双盲匿名化泄露风险扫描（只读不改字） ────────────────────

def test_scan_anonymity_risks_detects_leaks_and_renders_html():
    blocks = [
        {"type": "title", "text": "数字经济与企业创新"},
        {"type": "abstract", "text": "本文研究数字经济对企业创新的影响。"},
        {"type": "body", "text": "本文得到国家自然科学基金项目（72172001）资助。"},
        {"type": "body", "text": "作者感谢审稿专家和清华大学王教授的宝贵建议。"},
        {"type": "body", "text": "沿用笔者此前研究（张三，2023）的方法，本研究扩展样本。"},
        {"type": "body", "text": "如需复现数据请联系通讯邮箱 researcher@example.edu.cn。"},
        {"type": "body", "text": "这是一段完全正常的实证分析正文，不含任何泄露信息。"},
    ]
    risks = compliance_report.scan_anonymity_risks(blocks)
    kinds = {r["kind"] for r in risks}
    assert "基金/资助信息" in kinds
    assert "致谢与个人感谢" in kinds
    assert "第一人称自引暴露" in kinds
    assert "联系方式/主页残留" in kinds
    # 验证只读不改字
    assert blocks[2]["text"] == "本文得到国家自然科学基金项目（72172001）资助。"

    rules = app.rules_of("cjyj")
    ir = {"blocks": blocks}
    res = compliance_report.check(ir, rules)
    assert len(res.get("anonymity_risks") or []) >= 4
    html = render_compliance.render(ir, rules, res)
    assert "正文匿名化泄露风险扫描" in html
    assert "国家自然科学基金" in html


# ── P2: 多刊预体检矩阵 /triage-matrix ────────────────────────────────

def test_triage_matrix_get_and_post_with_job(tmp_path, monkeypatch):
    d = _make_job(tmp_path, monkeypatch)
    ir = {
        "blocks": [
            {"type": "title", "text": "数字经济与企业创新"},
            {"type": "abstract", "text": "本文研究数字经济对企业创新的影响。" * 15},
            {"type": "keywords", "text": "数字经济；企业创新；全要素生产率"},
            {"type": "english_title", "text": "Digital Economy and Firm Innovation"},
            {"type": "english_abstract", "text": "This paper studies firm innovation. " * 10},
            {"type": "english_keywords", "text": "Digital Economy; Firm Innovation"},
            {"type": "heading_1", "text": "一、引言"},
            {"type": "body", "text": "实证结果表明显著正向影响。" * 30},
            {"type": "reference_item", "text": "[1] 张三. 数字经济研究[J]. 经济研究, 2023(1): 1-15."},
        ],
    }
    (d / "manuscript.ir.json").write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")

    client = app.app.test_client()
    r_get = client.get("/triage-matrix?job=abcdef123456")
    assert r_get.status_code == 200
    assert "多刊横向预体检" in r_get.get_data(as_text=True)

    r_post = client.post("/triage-matrix", data={
        "job": "abcdef123456",
        "journals": ["cjyj", "tjyj"],
    })
    assert r_post.status_code == 200
    html = r_post.get_data(as_text=True)
    assert "财经研究" in html
    assert "统计研究" in html
    assert "按此刊排版" in html


# ── P2: 视觉抽检 API 与路径守卫 ──────────────────────────────────────

def test_visual_preview_fallback_and_path_guard(tmp_path, monkeypatch):
    _make_job(tmp_path, monkeypatch)
    monkeypatch.setattr(visual_preview, "_find_soffice", lambda: None)
    monkeypatch.setattr(visual_preview, "_com_docx_to_pdf", lambda *a, **k: (False, ""))

    client = app.app.test_client()
    r = client.post("/job/abcdef123456/visual-preview")
    assert r.status_code == 200
    data = r.get_json()
    assert data["ok"] is False
    assert "LibreOffice" in data["message"]

    # 路径穿越防护
    r_bad = client.get("/job/abcdef123456/preview/..%2Fmeta.json")
    assert r_bad.status_code == 404


# ── P0/P1: 元数据纠偏字段与前端模板关键元素 ──────────────────────────

def test_details_metadata_override_persists():
    form = {
        "meta_title": "纠偏后的主标题",
        "meta_authors": "李四，王五",
        "meta_keywords": "人工智能；治理",
    }
    collected, oversized = details_helper.collect_details_form(form, {})
    assert oversized == []
    assert collected["meta_title"] == "纠偏后的主标题"
    assert collected["meta_authors"] == "李四，王五"
    assert collected["meta_keywords"] == "人工智能；治理"


def test_frontend_templates_contain_pm_upgrades(tmp_path, monkeypatch):
    _make_job(tmp_path, monkeypatch)
    client = app.app.test_client()

    ws = client.get("/workspace").get_data(as_text=True)
    assert "格式查询与期刊库" in ws
    assert 'id="confirmDialog"' in ws
    assert "/static/js/ui.js" in ws
    assert "window.getSelection" in ws  # 桌面右键复制白名单

    js_page = client.get("/journals").get_data(as_text=True)
    assert 'id="jSearch"' in js_page
    assert "/journals/import" in js_page
    assert "/export" in js_page

    diff_page = client.get("/job/abcdef123456/diff?to=tjyj").get_data(as_text=True)
    assert "按此差异换刊重排" in diff_page

    monkeypatch.setattr(app.author_profile, "PROFILE_PATH", tmp_path / "p.json")
    app.author_profile.set_enabled(True)
    app.author_profile.update_field("author_name", "测试作者")
    st_page = client.get("/settings").get_data(as_text=True)
    assert "confirm(" not in st_page
    assert "data-confirm" in st_page


# ── P0: 桌面壳 export_job_folder / open_folder ───────────────────────

def test_desktop_bridge_export_job_folder(tmp_path, monkeypatch):
    _make_job(tmp_path, monkeypatch)
    # 构造一份内存 ZIP 模拟 /job/<id>/download/bundle
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("样本论文-经济研究-20261220/样本论文-经济研究-匿名稿.docx", b"anon")
        zf.writestr("样本论文-经济研究-20261220/样本论文-经济研究-署名稿.docx", b"named")
    zip_bytes = buf.getvalue()

    fake_webview = types.SimpleNamespace(FOLDER_DIALOG=20)
    monkeypatch.setitem(sys.modules, "webview", fake_webview)

    export_root = tmp_path / "exports"
    export_root.mkdir()

    class _FakeWin:
        def create_file_dialog(self, kind):
            assert kind == 20
            return (str(export_root),)

    bridge = desktop.ShellBridge()
    bridge._window = _FakeWin()
    monkeypatch.setattr(
        bridge, "_fetch", lambda path: (zip_bytes, "样本论文-经济研究-20261220.zip")
    )

    res = bridge.export_job_folder("abcdef123456")
    assert res["ok"] is True
    assert res["count"] == 2
    out_dir = Path(res["dir"])
    assert out_dir.is_dir()
    assert len(list(out_dir.iterdir())) == 2
