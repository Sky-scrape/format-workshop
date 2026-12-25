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


def test_workspace_has_optional_unchecked_fast_track_checkbox():
    client = web_app.app.test_client()
    html = client.get("/workspace").get_data(as_text=True)
    assert 'name="fast_track"' in html
    assert 'value="1"' in html
    assert 'id="fastTrackInput"' in html
    # 默认不勾选，确保旧契约默认 302 /details
    assert 'id="fastTrackInput" checked' not in html
    assert 'checked name="fast_track"' not in html


def test_convert_fast_track_default_and_direct_and_fallback(tmp_path, monkeypatch):
    import io

    monkeypatch.setattr(web_app, "WORK", tmp_path)
    calls = {"render": 0, "parse": 0}

    def fake_parse(d, jid, original):
        calls["parse"] += 1
        (d / "manuscript.ir.json").write_text(
            json.dumps({"blocks": [{"type": "title", "text": "快轨测试稿"}]}),
            encoding="utf-8",
        )

    def fake_render(d, jid, original, prepare=None):
        calls["render"] += 1
        if prepare:
            prepare()
        (d / f"manuscript.{jid}.docx").write_bytes(b"rendered")
        m = web_app.read_meta(d)
        m["docx"] = f"manuscript.{jid}.docx"
        m["stage"] = "rendered"
        web_app.write_meta(d, m)

    monkeypatch.setattr(web_app, "stage_parse", fake_parse)
    monkeypatch.setattr(web_app, "stage_render", fake_render)
    monkeypatch.setattr(web_app, "_rows_raw", lambda d, rules, strict=False: [])

    client = web_app.app.test_client()

    # 1) 默认不带 fast_track：仍 302 /details，不触发 stage_render
    monkeypatch.setattr(web_app, "blocking_missing", lambda rows, data, rules=None: [])
    r_def = client.post(
        "/convert",
        data={"journal": "tjyj", "file": (io.BytesIO(b"pk"), "a.docx")},
        content_type="multipart/form-data",
    )
    assert r_def.status_code == 302
    assert "/details" in r_def.headers["Location"]
    assert calls["render"] == 0

    # 2) fast_track=1 且无缺件：直出 302 /result/<job>
    r_fast = client.post(
        "/convert",
        data={
            "journal": "tjyj",
            "fast_track": "1",
            "file": (io.BytesIO(b"pk"), "b.docx"),
        },
        content_type="multipart/form-data",
    )
    assert r_fast.status_code == 302
    assert "/result/" in r_fast.headers["Location"]
    assert calls["render"] == 1

    # 3) fast_track=1 但有缺件：安全回退 302 /details
    monkeypatch.setattr(
        web_app, "blocking_missing", lambda rows, data, rules=None: ["英文摘要"]
    )
    r_fb = client.post(
        "/convert",
        data={
            "journal": "tjyj",
            "fast_track": "1",
            "file": (io.BytesIO(b"pk"), "c.docx"),
        },
        content_type="multipart/form-data",
    )
    assert r_fb.status_code == 302
    assert "/details" in r_fb.headers["Location"]
    assert calls["render"] == 1


def test_convert_fast_track_uses_manuscript_profile_prefill(tmp_path, monkeypatch):
    import io
    import state_db

    monkeypatch.setattr(web_app, "WORK", tmp_path)
    captured = {}

    def fake_parse(d, jid, original):
        (d / "manuscript.ir.json").write_text(
            json.dumps({"blocks": [{"type": "title", "text": "返修稿件标题"}]}),
            encoding="utf-8",
        )

    def fake_render(d, jid, original, prepare=None):
        if prepare:
            prepare()
        captured["details"] = web_app.read_json_safe(d / "details.json")
        (d / f"manuscript.{jid}.docx").write_bytes(b"rendered")
        m = web_app.read_meta(d)
        m["docx"] = f"manuscript.{jid}.docx"
        m["stage"] = "rendered"
        web_app.write_meta(d, m)

    mkey, mtitle = state_db.manuscript_key(
        {"blocks": [{"type": "title", "text": "返修稿件标题"}]}, "rev.docx"
    )
    state_db.save_manuscript_details(
        tmp_path, mkey, mtitle, {"abstract_en": "Saved abstract"}, journal="tjyj"
    )

    monkeypatch.setattr(web_app, "stage_parse", fake_parse)
    monkeypatch.setattr(web_app, "stage_render", fake_render)
    monkeypatch.setattr(web_app, "_rows_raw", lambda d, rules, strict=False: [])
    monkeypatch.setattr(
        web_app,
        "blocking_missing",
        lambda rows, data, rules=None: [] if data.get("abstract_en") else ["英文摘要"],
    )

    client = web_app.app.test_client()
    r = client.post(
        "/convert",
        data={
            "journal": "tjyj",
            "fast_track": "1",
            "file": (io.BytesIO(b"pk"), "rev_v2.docx"),
        },
        content_type="multipart/form-data",
    )
    assert r.status_code == 302
    assert "/result/" in r.headers["Location"]
    assert captured["details"]["abstract_en"] == "Saved abstract"


def _make_rendered_job(work: Path, job: str = "112233445566", journal: str = "tjyj"):
    d = work / job
    d.mkdir(parents=True, exist_ok=True)
    (d / "manuscript.docx").write_bytes(b"src-docx")
    (d / "manuscript.ir.json").write_text(json.dumps({"blocks": []}), encoding="utf-8")
    (d / "details.json").write_text(json.dumps({"affiliation_zh": "北大"}), encoding="utf-8")
    (d / "reject.json").write_text(json.dumps({"ids": ["old-rej-1"]}), encoding="utf-8")
    (d / f"manuscript.{journal}.docx").write_bytes(b"out-docx")
    (d / "triage.html").write_text("<html><body>triage</body></html>", encoding="utf-8")
    (d / "audit.html").write_text("<html><body>audit</body></html>", encoding="utf-8")
    web_app.write_meta(
        d,
        {
            "job": job,
            "journal": journal,
            "journal_name": "统计研究" if journal == "tjyj" else journal,
            "original": "demo.docx",
            "stem": "demo",
            "docx": f"manuscript.{journal}.docx",
            "stage": "rendered",
            "audit_total": 1,
        },
    )
    return d


def test_switch_journal_success_clears_reject_and_guards(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    d = _make_rendered_job(tmp_path)
    render_calls = []

    def fake_render(job_dir, jid, original, prepare=None):
        render_calls.append(jid)
        if prepare:
            prepare()
        assert not (job_dir / "reject.json").exists()
        (job_dir / f"manuscript.{jid}.docx").write_bytes(b"new-out")
        m = web_app.read_meta(job_dir)
        m["journal"] = jid
        m["docx"] = f"manuscript.{jid}.docx"
        web_app.write_meta(job_dir, m)

    monkeypatch.setattr(web_app, "stage_render", fake_render)
    monkeypatch.setattr(web_app, "_rows_raw", lambda job_dir, rules, strict=False: [])
    monkeypatch.setattr(web_app, "blocking_missing", lambda rows, data, rules=None: [])
    monkeypatch.setattr(web_app, "_run_preflight", lambda job_dir, jid: None)

    client = web_app.app.test_client()

    # 非法 job id -> 404
    assert client.post("/job/bad!/switch_journal", data={"journal": "cjyj"}).status_code == 404
    # 非法 jid -> 400
    assert client.post(f"/job/{d.name}/switch_journal", data={"journal": "../cjyj"}).status_code == 400
    assert client.post(f"/job/{d.name}/switch_journal", data={"journal": "nonexistent_j"}).status_code == 400

    # 同刊：不重复渲染，保留原 reject.json，302 /result/<job>
    r_same = client.post(f"/job/{d.name}/switch_journal", data={"journal": "tjyj"})
    assert r_same.status_code == 302
    assert r_same.headers["Location"].endswith(f"/result/{d.name}")
    assert render_calls == []
    assert (d / "reject.json").is_file()

    # 成功切刊：清空 reject.json，更新 meta["journal"]，302 /result/<job>
    r_ok = client.post(f"/job/{d.name}/switch_journal", data={"journal": "cjyj"})
    assert r_ok.status_code == 302
    assert r_ok.headers["Location"].endswith(f"/result/{d.name}")
    assert render_calls == ["cjyj"]
    assert web_app.read_meta(d)["journal"] == "cjyj"
    assert not (d / "reject.json").exists()


def test_switch_journal_busy_and_missing_details_and_rollback(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    d = _make_rendered_job(tmp_path)
    client = web_app.app.test_client()

    # 忙碌锁 -> busy_page（不破坏 reject.json 和 meta）
    lock = web_app.job_lock(d.name)
    assert lock.acquire(blocking=False)
    try:
        r_busy = client.post(f"/job/{d.name}/switch_journal", data={"journal": "cjyj"})
        assert r_busy.status_code in (200, 409)
        assert "正在处理" in r_busy.get_data(as_text=True) or "繁忙" in r_busy.get_data(as_text=True) or "稍候" in r_busy.get_data(as_text=True)
        assert web_app.read_meta(d)["journal"] == "tjyj"
        assert (d / "reject.json").is_file()
    finally:
        lock.release()

    # 新刊缺件 -> 302 /job/<id>/details?journal=cjyj
    monkeypatch.setattr(web_app, "_rows_raw", lambda job_dir, rules, strict=False: [])
    monkeypatch.setattr(web_app, "blocking_missing", lambda rows, data, rules=None: ["通讯作者"])
    r_miss = client.post(f"/job/{d.name}/switch_journal", data={"journal": "cjyj"})
    assert r_miss.status_code == 302
    assert f"/job/{d.name}/details" in r_miss.headers["Location"]
    assert "journal=cjyj" in r_miss.headers["Location"]
    assert (d / "reject.json").is_file()

    # 渲染异常 -> 回退恢复 reject.json，不破坏原任务 meta["journal"]
    monkeypatch.setattr(web_app, "blocking_missing", lambda rows, data, rules=None: [])

    def boom_render(job_dir, jid, original, prepare=None):
        if prepare:
            prepare()
        raise web_app.ConvertError("mock fail", "hint", "detail")

    monkeypatch.setattr(web_app, "stage_render", boom_render)
    r_fail = client.post(f"/job/{d.name}/switch_journal", data={"journal": "cjyj"})
    assert r_fail.status_code == 200
    assert web_app.read_meta(d)["journal"] == "tjyj"
    assert json.loads((d / "reject.json").read_text(encoding="utf-8")) == {"ids": ["old-rej-1"]}


def test_result_page_native_reject_switch_journal_and_scroll_restore(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    d = _make_rendered_job(tmp_path, job="aabbccddeeff", journal="tjyj")
    (d / "manuscript.tjyj.audit.json").write_text(
        json.dumps(
            {
                "items": [
                    {
                        "id": "rej-1",
                        "action": "标题重新编号",
                        "kind": "change",
                        "before": "1. 引言",
                        "after": "一、引言",
                        "target": "heading1",
                        "changed": True,
                    },
                    {
                        "id": "nonrej-1",
                        "action": "正文段距统一",
                        "kind": "change",
                        "before": "12pt",
                        "after": "0pt",
                        "target": "body",
                        "changed": True,
                    },
                ]
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    (d / "reject.json").write_text(json.dumps({"ids": ["rej-1", "far-id-300"]}), encoding="utf-8")

    client = web_app.app.test_client()
    r = client.get(f"/result/{d.name}")
    assert r.status_code == 200
    html = r.get_data(as_text=True)

    # 原生驳回表单严格限定在 REJECTABLE 范围内，且保留超出预览窗口的已驳回 ID
    assert 'id="auditNativeRejectForm"' in html
    assert f'action="/job/{d.name}/reject"' in html
    assert 'value="rej-1" checked' in html
    assert 'name="rid" value="far-id-300"' in html
    assert 'value="nonrej-1"' not in html

    # 一键换刊表单直连 switch_journal 且保留 #retryForm
    assert f'action="/job/{d.name}/switch_journal"' in html
    assert 'id="retryForm"' in html

    # 驳回后恢复 tab + scrollY 钩子（按 job id 区分，读取即清除）
    assert f"result_restore_{d.name}" in html
    assert "sessionStorage.removeItem(RESULT_STATE_KEY)" in html
    assert "bindIframeRejectForm" in html
