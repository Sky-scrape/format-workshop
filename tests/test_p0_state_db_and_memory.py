"""Wave P0-3 测试：SQLite 任务索引、历史页检索筛选与审稿返修记忆（Manuscript Profile）。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import app as web_app
import state_db


def test_manuscript_key_groups_revisions_by_title_or_cleaned_stem():
    ir_v1 = {"blocks": [{"idx": 0, "type": "title", "text": "数字经济与企业创新效率研究"}]}
    ir_v2 = {"blocks": [{"idx": 0, "type": "title", "text": "数字经济与企业创新效率研究！"}]}
    k1, t1 = state_db.manuscript_key(ir_v1, "初稿.docx")
    k2, t2 = state_db.manuscript_key(ir_v2, "终稿_v3_20261220.docx")
    assert k1 and k1 == k2
    assert "数字经济" in t1 and "数字经济" in t2

    # 无标题块时，去版本后缀的文件名主干应归入同一指纹
    ka, _ = state_db.manuscript_key({"blocks": []}, "绿色金融实证_初稿.docx")
    kb, _ = state_db.manuscript_key({"blocks": []}, "绿色金融实证_返修稿v2_20261220.docx")
    assert ka and ka == kb


def test_manuscript_memory_prefills_details_on_revision_without_overwriting_current(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    ir = {
        "blocks": [
            {"idx": 0, "type": "title", "text": "供应链韧性与资本市场定价"},
            {"idx": 1, "type": "body", "text": "这是一段正文。"},
        ],
        "stats": {"title": 1, "body": 1},
    }
    mkey, mtitle = state_db.manuscript_key(ir, "供应链_初稿.docx")
    assert state_db.save_manuscript_details(
        tmp_path,
        mkey,
        mtitle,
        {
            "english_abstract": "Saved English abstract from round 1.",
            "funding": "国家自然科学基金（72000001）",
        },
        journal="tjyj",
    )

    # 二稿任务目录：未填 details.json 时应自动从返修记忆预填
    job = "aaa111bbb222"
    d = tmp_path / job
    d.mkdir()
    (d / "manuscript.ir.json").write_text(json.dumps(ir, ensure_ascii=False), encoding="utf-8")
    (d / "meta.json").write_text(
        json.dumps({"job": job, "journal": "tjyj", "original": "供应链_返修稿v2.docx", "stage": "details"}, ensure_ascii=False),
        encoding="utf-8",
    )

    client = web_app.app.test_client()
    r = client.get(f"/job/{job}/details")
    assert r.status_code == 200
    html = r.get_data(as_text=True)
    assert 'id="manuscriptMemoryBanner"' in html
    assert "Saved English abstract from round 1." in html
    assert "国家自然科学基金（72000001）" in html

    # 若当前任务已有自己的 details.json，当前值优先于返修记忆
    (d / "details.json").write_text(
        json.dumps({"funding": "本轮更新后的基金号（72999999）"}, ensure_ascii=False),
        encoding="utf-8",
    )
    r2 = client.get(f"/job/{job}/details")
    html2 = r2.get_data(as_text=True)
    assert "本轮更新后的基金号（72999999）" in html2
    assert "国家自然科学基金（72000001）" not in html2
    assert "Saved English abstract from round 1." in html2


def test_manuscript_memory_restores_ir_overrides_without_touching_text(tmp_path):
    ir_round1 = {
        "blocks": [
            {"idx": 0, "type": "title", "text": "政策冲击与区域经济增长"},
            {"idx": 1, "type": "heading1", "text": "二、研究设计与模型设定"},
            {"idx": 2, "type": "table", "text": "表1 描述性统计"},
        ],
        "stats": {"title": 1, "heading1": 1, "table": 1},
    }
    mkey, mtitle = state_db.manuscript_key(ir_round1, "政策冲击_初稿.docx")
    saved_n = state_db.save_manuscript_overrides(tmp_path, mkey, mtitle, ir_round1, {"1": "heading1", "2": "body"})
    assert saved_n == 1  # table 只读不被记录

    # 模拟二稿新解析出的 IR（下标变化，且“二、研究设计与模型设定”又被误判成了 body）
    ir_round2 = {
        "blocks": [
            {"idx": 0, "type": "title", "text": "政策冲击与区域经济增长"},
            {"idx": 1, "type": "body", "text": "新增一段引言。"},
            {"idx": 2, "type": "body", "text": "二、研究设计与模型设定"},
            {"idx": 3, "type": "table", "text": "表1 描述性统计"},
        ],
        "stats": {"title": 1, "body": 2, "table": 1},
    }
    orig_texts = [b["text"] for b in ir_round2["blocks"]]
    prof = state_db.load_manuscript_profile(tmp_path, mkey)
    restored_ir, count = state_db.apply_saved_overrides_to_ir(ir_round2, prof["ir_overrides"])

    assert count == 1
    assert restored_ir["blocks"][2]["type"] == "heading1"
    assert restored_ir["blocks"][2]["memory_restored"] is True
    assert restored_ir["blocks"][3]["type"] == "table"
    assert restored_ir["memory_restored_count"] == 1
    assert [b["text"] for b in restored_ir["blocks"]] == orig_texts


def test_history_sqlite_search_and_status_filter(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)

    def _mk_job(jid_hex, original, journal_name, stage, *, pinned=False, failed=False, rendered=False):
        jd = tmp_path / jid_hex
        jd.mkdir()
        meta = {
            "job": jid_hex,
            "original": original,
            "journal": "tjyj",
            "journal_name": journal_name,
            "stage": stage,
            "pinned": pinned,
            "created": "2026-12-20 01:00",
        }
        (jd / "manuscript.ir.json").write_text('{"blocks":[{"idx":0,"type":"body","text":"x"}]}', encoding="utf-8")
        if rendered:
            (jd / "manuscript.tjyj.docx").write_bytes(b"fake")
            meta["docx"] = "manuscript.tjyj.docx"
            meta["audit_total"] = 12
        if failed:
            (jd / "error.json").write_text('{"title":"err"}', encoding="utf-8")
        (jd / "meta.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

    _mk_job("111111aaaaaa", "绿色金融论文.docx", "统计研究", "rendered", pinned=True, rendered=True)
    _mk_job("222222bbbbbb", "人工智能论文.docx", "经济研究", "details")
    _mk_job("333333cccccc", "坏文件测试.docx", "管理世界", "uploaded", failed=True)

    client = web_app.app.test_client()

    # 按关键词搜索
    r_q = client.get("/history?q=绿色金融")
    assert r_q.status_code == 200
    body_q = r_q.get_data(as_text=True)
    assert "绿色金融论文.docx" in body_q
    assert "人工智能论文.docx" not in body_q
    assert (tmp_path / "atelier.db").is_file()

    # 按状态筛选：已置顶
    r_pin = client.get("/history?status=pinned")
    body_pin = r_pin.get_data(as_text=True)
    assert "绿色金融论文.docx" in body_pin
    assert "人工智能论文.docx" not in body_pin

    # 按状态筛选：失败
    r_fail = client.get("/history?status=failed")
    body_fail = r_fail.get_data(as_text=True)
    assert "坏文件测试.docx" in body_fail
    assert "绿色金融论文.docx" not in body_fail
