"""Wave P0-2 测试：交互式 IR 结构大纲纠偏 + 原稿/成品并排视觉 Diff 预览。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import app as web_app
import ir_editor
import visual_preview


def _sample_ir():
    return {
        "blocks": [
            {"idx": 0, "type": "front_matter", "text": "某实证研究标题"},
            {"idx": 1, "type": "body", "text": "二、研究设计"},
            {"idx": 2, "type": "body", "text": "这是一段带句号的正常正文段落，用于验证不会被标成疑似标题。"},
            {"idx": 3, "type": "body", "text": "三、实证结果", "ai_upgraded": True},
            {"idx": 4, "type": "table", "text": "表1 回归结果"},
            {"idx": 5, "type": "figure", "text": ""},
        ],
        "stats": {"front_matter": 1, "body": 3, "table": 1, "figure": 1},
    }


def test_outline_summary_flags_uncertain_and_protects_readonly():
    summary = ir_editor.outline_summary(_sample_ir())
    assert summary["total"] == 6
    assert summary["uncertain_count"] == 3  # idx 0 (front_matter), 1 (short no-punct body), 3 (ai_upgraded)
    assert summary["manual_count"] == 0
    by_idx = {it["idx"]: it for it in summary["items"]}

    assert by_idx[0]["uncertain"] is True and by_idx[0]["editable"] is True
    assert by_idx[1]["uncertain"] is True and by_idx[1]["editable"] is True
    assert by_idx[2]["uncertain"] is False and by_idx[2]["editable"] is True
    assert by_idx[3]["uncertain"] is True and by_idx[3]["editable"] is True
    assert by_idx[4]["editable"] is False and by_idx[4]["uncertain"] is False
    assert by_idx[5]["editable"] is False and by_idx[5]["snippet"] == "图片对象（只读）"


def test_apply_block_overrides_updates_type_and_never_touches_text():
    ir = _sample_ir()
    orig_texts = [b["text"] for b in ir["blocks"]]

    new_ir, changed = ir_editor.apply_block_overrides(
        ir,
        {
            "0": "title",
            "1": "heading1",
            "4": "body",          # table 只读，应被忽略
            "2": "invalid_type",  # 非法类型，应被忽略
            "bad": "heading2",    # 非整数 idx，应被忽略
        },
    )
    assert changed == 2
    # 原对象未被就地修改
    assert ir["blocks"][0]["type"] == "front_matter"
    # 新对象已更新类型并标记 manual_type
    assert new_ir["blocks"][0]["type"] == "title"
    assert new_ir["blocks"][0]["manual_type"] is True
    assert new_ir["blocks"][1]["type"] == "heading1"
    assert new_ir["blocks"][1]["manual_type"] is True
    # 只读块与非法类型保持不变
    assert new_ir["blocks"][4]["type"] == "table"
    assert new_ir["blocks"][2]["type"] == "body"
    # 统计同步重算
    assert new_ir["stats"]["title"] == 1
    assert new_ir["stats"]["heading1"] == 1
    assert new_ir["stats"]["body"] == 2
    assert "front_matter" not in new_ir["stats"]
    # 红线：所有块正文文字字节级不变
    assert [b["text"] for b in new_ir["blocks"]] == orig_texts


def test_ir_outline_route_updates_ir_and_handles_errors(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "abc123def456"
    d = tmp_path / job
    d.mkdir()
    ir_path = d / "manuscript.ir.json"
    ir_path.write_text(json.dumps(_sample_ir(), ensure_ascii=False), encoding="utf-8")
    (d / "meta.json").write_text(
        json.dumps({"job": job, "journal": "tjyj", "original": "demo.docx", "stage": "details"}, ensure_ascii=False),
        encoding="utf-8",
    )

    # 避免真正跑全量 compliance_report 耗时，仅验证被触发
    called = []
    monkeypatch.setattr(web_app, "run", lambda args, **kw: called.append(args))

    client = web_app.app.test_client()

    # 1. details 页面渲染出结构大纲折叠区
    r_det = client.get(f"/job/{job}/details")
    assert r_det.status_code == 200
    html = r_det.get_data(as_text=True)
    assert 'id="irOutlineFold"' in html
    assert "二、研究设计" in html

    # 2. 缺少 overrides 返回 400
    r_bad = client.post(f"/job/{job}/ir-outline", json={"foo": "bar"})
    assert r_bad.status_code == 400
    assert r_bad.get_json()["ok"] is False

    # 3. 正常保存纠偏：原子落盘、刷新体检、不改文字
    r_ok = client.post(
        f"/job/{job}/ir-outline",
        json={"overrides": {"0": "title", "1": "heading1", "4": "body"}},
    )
    assert r_ok.status_code == 200
    data = r_ok.get_json()
    assert data["ok"] is True
    assert data["changed"] == 2
    assert data["outline"]["manual_count"] == 2
    assert len(called) == 1 and str(called[0][0]) == "tools/compliance_report.py"

    saved_ir = json.loads(ir_path.read_text(encoding="utf-8"))
    assert saved_ir["blocks"][0]["type"] == "title"
    assert saved_ir["blocks"][0]["text"] == "某实证研究标题"
    assert saved_ir["blocks"][1]["type"] == "heading1"
    assert saved_ir["blocks"][4]["type"] == "table"

    # 4. 锁被占用时返回 409
    lock = web_app.job_lock(job)
    assert lock.acquire(blocking=False)
    try:
        r_busy = client.post(f"/job/{job}/ir-outline", json={"overrides": {"2": "heading2"}})
        assert r_busy.status_code == 409
        assert r_busy.get_json()["ok"] is False
    finally:
        lock.release()


def test_render_compare_preview_and_orig_route(tmp_path, monkeypatch):
    orig = tmp_path / "manuscript.docx"
    out = tmp_path / "manuscript.tjyj.docx"
    orig.write_bytes(b"fake-orig")
    out.write_bytes(b"fake-out")

    def fake_render(docx_path, out_dir, max_pages=2, prefix="preview_p"):
        names = [f"{prefix}1.png", f"{prefix}2.png"][:max_pages]
        for n in names:
            (Path(out_dir) / n).write_bytes(b"\x89PNG\r\n\x1a\nfake")
        return True, names, "ok"

    monkeypatch.setattr(visual_preview, "render_preview", fake_render)
    res = visual_preview.render_compare_preview(orig, out, tmp_path, max_pages=2)
    assert res["ok"] is True
    assert res["images"] == ["preview_p1.png", "preview_p2.png"]
    assert res["orig_images"] == ["orig_p1.png", "orig_p2.png"]

    # 路由级测试：POST /visual-preview 返回两组 URL，GET /preview/orig_p1.png 可访问，非法名 404
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "fedcba654321"
    jd = tmp_path / job
    jd.mkdir()
    (jd / "manuscript.docx").write_bytes(b"fake-orig")
    (jd / "manuscript.tjyj.docx").write_bytes(b"fake-out")
    (jd / "meta.json").write_text(
        json.dumps({"job": job, "journal": "tjyj", "docx": "manuscript.tjyj.docx"}, ensure_ascii=False),
        encoding="utf-8",
    )

    client = web_app.app.test_client()
    r_vp = client.post(f"/job/{job}/visual-preview")
    assert r_vp.status_code == 200
    payload = r_vp.get_json()
    assert payload["ok"] is True
    assert payload["images"] == [f"/job/{job}/preview/preview_p1.png", f"/job/{job}/preview/preview_p2.png"]
    assert payload["orig_images"] == [f"/job/{job}/preview/orig_p1.png", f"/job/{job}/preview/orig_p2.png"]

    r_img = client.get(f"/job/{job}/preview/orig_p1.png")
    assert r_img.status_code == 200
    assert r_img.mimetype == "image/png"

    assert client.get(f"/job/{job}/preview/orig_p9.png").status_code == 404
    assert client.get(f"/job/{job}/preview/..%2Fmeta.json").status_code == 404
