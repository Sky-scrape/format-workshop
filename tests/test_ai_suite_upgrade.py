"""AI 深度接入全栈升级测试：
- 基础设施：任务分流模型路由、可逆隐私脱敏、SQLite 响应缓存、动态 Few-shot 闭环、Ollama 探测、设置页持久化；
- 5 大只读/草稿工作流与 Flask 路由：参考文献结构化与引用核验、语义级匿名泄露扫描、补录草稿生成、VLM 视觉巡检、投稿顾问；
- 双源融合建库：infer_ruleset.infer_hybrid（样刊 XML 实测 + 稿约 AI 抽取 + 冲突标注）。
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

from docx import Document
from docx.shared import Mm, Pt

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(ROOT / "tools") not in sys.path:
    sys.path.insert(0, str(ROOT / "tools"))

import app as web_app
import ai_assist
import ai_workflows
import extract_journal
import infer_ruleset
import state_db


def _sample_ir() -> dict:
    return {
        "schema_version": "0.1",
        "stats": {"body": 4, "tables": 1, "figures": 0, "chars": 6500},
        "blocks": [
            {"idx": 0, "type": "title", "text": "数字经济与企业创新效率研究"},
            {"idx": 1, "type": "abstract", "text": "本文基于2012—2023年沪深A股样本研究数字化转型对企业创新的影响。"},
            {"idx": 2, "type": "keywords", "text": "数字化转型；企业创新；全要素生产率"},
            {"idx": 3, "type": "heading1", "text": "一、引言"},
            {"idx": 4, "type": "body", "text": "笔者前期研究（张三，2022）已初步讨论了相关机制[1]，本文进一步扩展[9]。"},
            {"idx": 5, "type": "body", "text": "本课题组依托某重点实验室收集了微观企业数据，联系邮箱 test@univ.edu.cn。"},
            {"idx": 6, "type": "reference_item", "text": "[1] 张三. 数字经济研究[J]. 经济研究, 2022(5): 12-25."},
            {"idx": 7, "type": "reference_item", "text": "[2] 李四. 创新效率测度[J]. 金融研究."},
        ],
    }


def _setup_job(work_dir: Path, job: str = "a11234567890", *, with_docx: bool = True) -> Path:
    d = work_dir / job
    d.mkdir(parents=True, exist_ok=True)
    (d / "manuscript.ir.json").write_text(json.dumps(_sample_ir(), ensure_ascii=False), encoding="utf-8")
    meta = {
        "job": job,
        "journal": "tjyj",
        "journal_name": "统计研究",
        "original": "demo.docx",
        "stem": "demo",
        "stage": "rendered" if with_docx else "details",
        "docx": "manuscript.tjyj.docx" if with_docx else "",
        "audit_total": 12,
    }
    (d / "meta.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
    if with_docx:
        (d / "manuscript.tjyj.docx").write_bytes(b"PK\x03\x04dummy")
        (d / "triage.html").write_text("<html>triage</html>", encoding="utf-8")
        (d / "audit.html").write_text("<html>audit</html>", encoding="utf-8")
    return d


def _ai_cfg_on() -> dict:
    return {
        **ai_assist.DEFAULTS,
        "enabled": True,
        "base_url": "https://api.example.invalid/v1",
        "model": "base-model",
        "model_fast": "fast-model",
        "model_reasoning": "reason-model",
        "model_vision": "vision-model",
        "api_key": "sk-test-key",
        "privacy_redact": True,
        "cache_enabled": True,
    }


def test_pii_redaction_roundtrip_and_model_routing():
    raw = "作者邮箱 alice@tsinghua.edu.cn，手机 13812345678，国家自然科学基金（72101234）资助。"
    redacted, mapping = ai_assist.redact_pii(raw)
    assert "alice@tsinghua.edu.cn" not in redacted
    assert "13812345678" not in redacted
    assert "72101234" not in redacted
    assert mapping
    assert ai_assist.restore_pii(redacted, mapping) == raw

    cfg = _ai_cfg_on()
    assert ai_assist.resolve_model(cfg, "fast") == "fast-model"
    assert ai_assist.resolve_model(cfg, "reasoning") == "reason-model"
    assert ai_assist.resolve_model(cfg, "vision") == "vision-model"
    assert ai_assist.resolve_model(cfg, "default") == "base-model"

    assert ai_assist.is_local_endpoint("http://127.0.0.1:11434/v1") is True
    assert ai_assist.is_local_endpoint("http://localhost:11434/v1") is True
    assert ai_assist.is_local_endpoint("https://api.example.invalid/v1") is False


def test_state_db_ai_cache_and_fewshot(tmp_path):
    assert state_db.get_ai_cache(tmp_path, "k1") is None
    state_db.set_ai_cache(tmp_path, "k1", "m1", "fast", '{"ok":true}')
    assert state_db.get_ai_cache(tmp_path, "k1") == '{"ok":true}'

    n = state_db.record_fewshot_examples(
        tmp_path,
        [
            {"snippet": "表 1 描述性统计", "old_type": "body", "new_type": "table_caption"},
            {"snippet": "表 1 描述性统计", "old_type": "body", "new_type": "table_caption"},
            {"snippet": "注：数据来源于CSMAR。", "old_type": "body", "new_type": "table_note"},
        ],
        journal="tjyj",
    )
    assert n == 3
    recent = state_db.recent_fewshot_examples(tmp_path, limit=5)
    assert len(recent) == 2
    assert {r["new_type"] for r in recent} == {"table_caption", "table_note"}


def test_settings_persists_ai_routing_and_ollama_detect_api(tmp_path, monkeypatch):
    cfg_path = tmp_path / "ai.json"
    monkeypatch.setattr(ai_assist, "CONFIG_PATH", cfg_path)
    monkeypatch.setattr(
        ai_assist,
        "detect_ollama_models",
        lambda base_url="http://127.0.0.1:11434", timeout=3: (True, ["qwen2.5:7b", "llama3.2:latest"], "检测到 2 个本机模型"),
    )

    client = web_app.app.test_client()
    r_get = client.get("/settings")
    assert r_get.status_code == 200
    html = r_get.get_data(as_text=True)
    assert 'name="model_fast"' in html
    assert 'name="model_reasoning"' in html
    assert 'name="model_vision"' in html
    assert 'name="privacy_redact"' in html
    assert 'name="cache_enabled"' in html
    assert 'id="ollamaDetectBtn"' in html

    r_post = client.post(
        "/settings",
        data={
            "enabled": "on",
            "base_url": "http://127.0.0.1:11434/v1",
            "model": "qwen2.5:7b",
            "model_fast": "qwen2.5:3b",
            "model_reasoning": "qwen2.5:14b",
            "model_vision": "qwen2.5vl:7b",
            "api_key": "ollama",
            "send_mode": "snippet",
            "privacy_redact": "on",
            "cache_enabled": "on",
            "timeout": "45",
            "snippet_chars": "80",
        },
    )
    assert r_post.status_code == 200
    saved = ai_assist.load_config()
    assert saved["model_fast"] == "qwen2.5:3b"
    assert saved["model_reasoning"] == "qwen2.5:14b"
    assert saved["model_vision"] == "qwen2.5vl:7b"
    assert saved["privacy_redact"] is True
    assert saved["cache_enabled"] is True

    r_ol = client.get("/api/ai/ollama-models")
    assert r_ol.status_code == 200
    d = r_ol.get_json()
    assert d["ok"] is True
    assert d["models"] == ["qwen2.5:7b", "llama3.2:latest"]


def test_ai_workflows_and_job_routes(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "WORK", tmp_path)
    job = "a19876543210"
    d = _setup_job(tmp_path, job, with_docx=True)

    # 1. AI 未启用时所有 5 个路由均返回清晰 400
    monkeypatch.setattr(ai_assist, "load_config", lambda: {**ai_assist.DEFAULTS, "enabled": False})
    client = web_app.app.test_client()
    for ep, body in (
        (f"/job/{job}/ai/draft-field", {"field": "english_title"}),
        (f"/job/{job}/ai/anonymity-scan", {}),
        (f"/job/{job}/ai/ref-check", {}),
        (f"/job/{job}/ai/visual-inspect", {}),
        (f"/job/{job}/ai/advisor", {"question": "摘要超字数怎么办？"}),
    ):
        r = client.post(ep, json=body)
        assert r.status_code == 400
        assert r.get_json()["ok"] is False

    # 2. 启用 AI + monkeypatch _chat 验证全部 5 条工作流
    monkeypatch.setattr(ai_assist, "load_config", _ai_cfg_on)

    def fake_chat(cfg, messages, max_tokens=2048, *, json_mode=True, task="default", cache_dir=None):
        user_content = messages[-1]["content"]
        if task == "vision":
            return json.dumps({
                "score": 91,
                "summary": "首页版心对称，标题层级清晰。",
                "issues": [{"page": 1, "area": "表题", "severity": "low", "detail": "表1与正文间距略紧"}],
            }, ensure_ascii=False)
        if isinstance(user_content, str) and '"refs"' in user_content:
            return json.dumps({
                "refs": [
                    {"idx": 6, "authors": ["张三"], "year": "2022", "title": "数字经济研究", "journal": "经济研究", "volume": "", "issue": "5", "pages": "12-25", "ref_type": "J", "doi": ""},
                    {"idx": 7, "authors": ["李四"], "year": "", "title": "创新效率测度", "journal": "金融研究", "volume": "", "issue": "", "pages": "", "ref_type": "J", "doi": ""},
                ]
            }, ensure_ascii=False)
        if isinstance(user_content, str) and '"paragraphs"' in user_content:
            return json.dumps({
                "findings": [
                    {"idx": 4, "snippet": "笔者前期研究（张三，2022）", "leak_type": "隐性自引", "severity": "high", "suggestion": "改为第三人称客观引述"}
                ]
            }, ensure_ascii=False)
        if isinstance(user_content, str) and "作者提问" in user_content:
            return "1. 《统计研究》要求中文摘要精炼；2. 建议删去冗余背景句。"
        return "Digital Economy and Corporate Innovation Efficiency"

    monkeypatch.setattr(ai_assist, "_chat", fake_chat)

    # 2a. 草稿起草
    r_draft = client.post(f"/job/{job}/ai/draft-field", json={"field": "english_title"})
    assert r_draft.status_code == 200
    assert r_draft.get_json()["draft"] == "Digital Economy and Corporate Innovation Efficiency"
    # 非法字段返回 400
    assert client.post(f"/job/{job}/ai/draft-field", json={"field": "body"}).status_code == 400

    # 2b. 语义级匿名审查
    r_anon = client.post(f"/job/{job}/ai/anonymity-scan", json={})
    assert r_anon.status_code == 200
    anon_data = r_anon.get_json()
    assert anon_data["ok"] is True
    assert anon_data["count"] == 1
    assert anon_data["findings"][0]["leak_type"] == "隐性自引"

    # 2c. 参考文献结构化与引用交叉核验
    r_ref = client.post(f"/job/{job}/ai/ref-check", json={})
    assert r_ref.status_code == 200
    ref_data = r_ref.get_json()
    assert ref_data["check"]["total_refs"] == 2
    assert 9 in ref_data["check"]["out_of_range_citations"]
    assert len(ref_data["check"]["incomplete_refs"]) == 1
    assert ref_data["check"]["incomplete_refs"][0]["no"] == 2
    assert len(ref_data["check"]["uncited_refs"]) == 1

    # 2d. 视觉巡检：无预览图时 400；有 preview_p1.png 时 200
    assert client.post(f"/job/{job}/ai/visual-inspect", json={}).status_code == 400
    (d / "preview_p1.png").write_bytes(b"\x89PNG\r\n\x1a\nfake")
    r_vis = client.post(f"/job/{job}/ai/visual-inspect", json={})
    assert r_vis.status_code == 200
    assert r_vis.get_json()["report"]["score"] == 91

    # 2e. 投稿顾问问答
    r_adv = client.post(f"/job/{job}/ai/advisor", json={"question": "摘要超字数怎么办？"})
    assert r_adv.status_code == 200
    assert "统计研究" in r_adv.get_json()["answer"]

    # 3. 验证 UI 模板在 AI 启用时渲染入口
    r_res = client.get(f"/result/{job}")
    assert r_res.status_code == 200
    assert 'id="aiQaPanel"' in r_res.get_data(as_text=True)

    # 4. 验证 ir-outline 纠偏写入 Few-shot 闭环
    monkeypatch.setattr(web_app, "run", lambda *a, **kw: None)
    r_ir = client.post(f"/job/{job}/ir-outline", json={"overrides": {"5": "acknowledgement"}})
    assert r_ir.status_code == 200
    fs = state_db.recent_fewshot_examples(tmp_path, limit=5)
    assert any(x["new_type"] == "acknowledgement" for x in fs)


def test_infer_hybrid_merges_sample_layout_and_guide_policy(tmp_path, monkeypatch):
    # 构造带明确页边距与字号的样刊 DOCX
    sample = tmp_path / "sample.docx"
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.left_margin = Mm(26)
    sec.right_margin = Mm(26)
    p_title = doc.add_paragraph("测试样刊标题")
    p_title.runs[0].font.size = Pt(18)
    for i in range(4):
        p = doc.add_paragraph(f"这是第 {i + 1} 段较长的学术正文内容，用于验证样刊 XML 版式实测优先级与双源融合。")
        p.runs[0].font.size = Pt(10.5)
    doc.save(str(sample))

    guide = tmp_path / "guide.txt"
    guide.write_text("本刊实行双向匿名审稿，正文五号宋体，摘要不超过300字，采用作者-年份制。", encoding="utf-8")

    monkeypatch.setattr(ai_assist, "available", lambda cfg=None: True)
    monkeypatch.setattr(
        extract_journal,
        "ai_facts",
        lambda text, cfg, log=None: (
            {
                "body_size_pt": 12.0,  # 故意与样刊实测 10.5pt 冲突：版式类应采信样刊
                "citation_system": "author-year",
                "abstract_max_words": 300,
                "anonymous_review": True,
            },
            {
                "body_size_pt": "稿约称12pt",
                "citation_system": "采用作者-年份制",
                "abstract_max_words": "摘要不超过300字",
                "anonymous_review": "实行双向匿名审稿",
            },
            "",
            "",
        ),
    )

    rules, report, ev_text = infer_ruleset.infer_hybrid(
        sample,
        guide,
        jid="hybrid_demo",
        name_zh="融合测试刊",
    )
    assert rules["verification"]["authority"] == "hybrid"
    assert report["facts"]["body_size_pt"] == 10.5  # 样刊实测优先
    assert report["facts"]["citation_system"] == "author-year"  # 稿约规定优先
    assert report["facts"]["abstract_max_words"] == 300
    assert any(c["key"] == "body_size_pt" and c["chosen"] == "sample" for c in report["conflicts"])
    assert "双源融合摘要" in ev_text
