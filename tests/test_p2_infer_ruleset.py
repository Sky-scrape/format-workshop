"""Wave P2-1 测试：样刊 DOCX 纯本地反推规则集引擎与 Web 建刊入口。"""

from __future__ import annotations

import io
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools"))

import app as web_app
import infer_ruleset
import ruleset_schema


def _set_run_font(run, cn_font: str, latin_font: str, size_pt: float, bold: bool = False):
    run.bold = bold
    run.font.size = Pt(size_pt)
    rpr = run._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    rf.set(qn("w:eastAsia"), cn_font)
    rf.set(qn("w:ascii"), latin_font)
    rf.set(qn("w:hAnsi"), latin_font)


def _set_para_indent_and_spacing(p, indent_chars: float = 2.0, line_mult: float = 1.5):
    ppr = p._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLineChars"), str(int(indent_chars * 100)))
    ppr.append(ind)
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:line"), str(int(line_mult * 240)))
    sp.set(qn("w:lineRule"), "auto")
    ppr.append(sp)


def _build_sample_journal_docx(path: Path) -> Path:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.top_margin = Mm(22)
    sec.bottom_margin = Mm(24)
    sec.left_margin = Mm(28)
    sec.right_margin = Mm(28)
    cols = sec._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sec._sectPr.append(cols)
    cols.set(qn("w:num"), "2")

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(p_title.add_run("绿色金融政策与企业全要素生产率研究"), "黑体", "Times New Roman", 18, bold=True)

    p_abs = doc.add_paragraph()
    _set_run_font(
        p_abs.add_run("摘要：本文基于2012—2024年中国A股上市公司数据，实证检验绿色金融政策对企业生产率的影响机制。"),
        "楷体",
        "Times New Roman",
        9.5,
    )

    p_kw = doc.add_paragraph()
    _set_run_font(p_kw.add_run("关键词：绿色金融；全要素生产率；实证研究"), "楷体", "Times New Roman", 9.5)

    p_h1 = doc.add_paragraph()
    p_h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(p_h1.add_run("一、引言"), "黑体", "Times New Roman", 14, bold=True)

    for text in (
        "近年来绿色金融体系建设不断推进，学界围绕绿色信贷与企业创新展开了大量研究[1]。本文进一步考察资源配置渠道。",
        "已有文献指出融资约束缓解能够提升企业研发投入强度[2]，但对长期全要素生产率的影响尚缺乏系统证据。",
        "基于此，本文利用双重差分模型展开实证识别，为完善绿色金融政策提供经验证据[3]。",
    ):
        pb = doc.add_paragraph()
        pb.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _set_para_indent_and_spacing(pb, indent_chars=2.0, line_mult=1.5)
        _set_run_font(pb.add_run(text), "宋体", "Times New Roman", 10.5)

    p_h2 = doc.add_paragraph()
    _set_run_font(p_h2.add_run("（一）制度背景"), "黑体", "Times New Roman", 12, bold=True)

    p_tc = doc.add_paragraph()
    p_tc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_run_font(p_tc.add_run("表1 主要变量描述性统计"), "黑体", "Times New Roman", 10.5, bold=True)

    doc.save(str(path))
    return path


def test_infer_ruleset_from_sample_docx_measures_layout_accurately(tmp_path):
    sample = _build_sample_journal_docx(tmp_path / "sample_journal.docx")
    rules, report, ev_text = infer_ruleset.infer_from_docx(
        sample, jid="demo_sample", name_zh="示例核心期刊"
    )

    assert ruleset_schema.missing_required_keys(rules) == []
    assert report["ok_to_publish"] is True
    assert report["stats"]["extracted"] >= 10

    assert rules["journal"]["name_zh"] == "示例核心期刊"
    assert rules["page"]["size"] == "A4"
    assert abs(rules["page"]["margin_mm"]["top"] - 22.0) <= 0.3
    assert abs(rules["page"]["margin_mm"]["bottom"] - 24.0) <= 0.3
    assert abs(rules["page"]["margin_mm"]["left"] - 28.0) <= 0.3
    assert rules["page"]["columns"] == 2

    body = rules["typography"]["body"]
    assert body["font_cn"] == "宋体"
    assert body["font_latin"] == "Times New Roman"
    assert body["size_pt"] == 10.5
    assert body["first_line_indent_chars"] == 2.0
    assert body["line_spacing"]["mode"] == "multiple"
    assert body["line_spacing"]["value"] == 1.5

    assert rules["headings"]["numbering"] == "cn-hierarchical"
    assert rules["headings"]["level1"]["font_cn"] == "黑体"
    assert rules["headings"]["level1"]["size_pt"] == 14.0
    assert rules["citation"]["system"] == "numbered"
    assert rules["verification"]["authority"] == "template"
    assert "样刊 DOCX 纯本地实测报告" in ev_text


def test_web_journal_extract_sample_mode_works_without_ai(tmp_path, monkeypatch):
    monkeypatch.setattr(web_app, "DRAFT_DIR", tmp_path / "drafts")
    monkeypatch.setattr(web_app.ai_assist, "available", lambda *a, **kw: False)

    sample = _build_sample_journal_docx(tmp_path / "tpl.docx")
    client = web_app.app.test_client()

    # 1. 非 docx 上传走 sample 模式应被 400 拦下
    r_bad = client.post(
        "/journals/extract",
        data={
            "jid": "sample_bad",
            "name": "测试刊",
            "mode": "sample",
            "file": (io.BytesIO(b"hello"), "guide.txt"),
        },
        content_type="multipart/form-data",
    )
    assert r_bad.status_code == 400
    assert "只支持 .docx" in r_bad.get_data(as_text=True)

    # 2. 正常样刊 docx，即使无 AI 也可直接反推并跳转到复核页
    r_ok = client.post(
        "/journals/extract",
        data={
            "jid": "sample_ok",
            "name": "测试样刊",
            "mode": "sample",
            "file": (io.BytesIO(sample.read_bytes()), "tpl.docx"),
        },
        content_type="multipart/form-data",
    )
    assert r_ok.status_code == 302
    assert "/journals/draft/sample_ok" in r_ok.headers["Location"]
    draft_path = tmp_path / "drafts" / "sample_ok" / "draft.json"
    assert draft_path.is_file()
    saved = json.loads(draft_path.read_text(encoding="utf-8"))
    assert saved["typography"]["body"]["font_cn"] == "宋体"
    assert saved["page"]["columns"] == 2
