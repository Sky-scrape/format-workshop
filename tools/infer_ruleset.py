"""样刊 DOCX 反推规则集引擎（纯本地测量，无需 AI）。

输入一份目标期刊的官方 Word 模板或已录用样刊（.docx），直接解析底层 OOXML：
- 页面尺寸、页边距（mm）与分栏数
- 正文/标题/摘要/一级标题/表题/图题的字体、字号、加粗、对齐、行距与首行缩进（含样式继承解析）
- 标题编号体系（cn-hierarchical / arabic）与最大层级
- 引文体系（numbered / author-year）与刊物语言（zh / en）

输出与 extract_journal.extract 完全一致的 (rules, report, evidence_text) 三元组，
可直接进入 /journals/draft/<jid> 复核页核对、微调并一键发布。
"""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

import extract_journal
import parse_docx

_TWIPS_PER_MM = 1440.0 / 25.4
_TWIPS_PER_PT = 20.0

_ALIGN_MAP = {
    "both": "both",
    "justify": "both",
    "distribute": "both",
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
}

_CN_H1_RE = re.compile(r"^[一二三四五六七八九十]+、")
_CN_H2_RE = re.compile(r"^[（(][一二三四五六七八九十]+[）)]")
_ARABIC_H1_RE = re.compile(r"^\d+(?:\.\s*|\s+)(?!\d)")
_ARABIC_H2_RE = re.compile(r"^\d+\.\d+(?:\s+|\.)")
_BRACKET_CITE_RE = re.compile(r"\[\s*\d+(?:\s*[-–—,，]\s*\d+)*\s*\]")
_AY_CITE_RE = re.compile(r"[（(][^()（）]{1,36}[,，]\s*(?:19|20)\d{2}[a-z]?(?:[;；][^()（）]{1,40})?[）)]")
_CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def _twips_to_mm(val) -> float | None:
    try:
        return round(int(val) / _TWIPS_PER_MM, 1)
    except (TypeError, ValueError):
        return None


def _detect_page_size(w_mm: float | None, h_mm: float | None) -> str | None:
    if not w_mm or not h_mm:
        return None
    if abs(w_mm - 210) <= 4 and abs(h_mm - 297) <= 4:
        return "A4"
    if abs(w_mm - 182) <= 5 and abs(h_mm - 257) <= 5:
        return "B5"
    if abs(w_mm - 184) <= 6 and abs(h_mm - 260) <= 6:
        return "16开"
    if abs(w_mm - 185) <= 6 and abs(h_mm - 260) <= 6:
        return "16开"
    return None


def _build_style_maps(doc: Document):
    """构建样式继承链与文档默认格式（docDefaults），避免样式继承导致读出 None。"""
    styles_by_id = {}
    doc_rpr = None
    doc_ppr = None
    styles_el = getattr(doc.styles, "_element", None)
    if styles_el is not None:
        dd = styles_el.find(qn("w:docDefaults"))
        if dd is not None:
            rpr_def = dd.find(qn("w:rPrDefault"))
            if rpr_def is not None:
                doc_rpr = rpr_def.find(qn("w:rPr"))
            ppr_def = dd.find(qn("w:pPrDefault"))
            if ppr_def is not None:
                doc_ppr = ppr_def.find(qn("w:pPr"))
        for st in styles_el.findall(qn("w:style")):
            sid = st.get(qn("w:styleId"))
            if sid:
                styles_by_id[sid] = st
    return styles_by_id, doc_rpr, doc_ppr


def _style_chain(p_el, styles_by_id):
    """返回段落引用的样式继承链（从最具体到基类）。"""
    ppr = p_el.find(qn("w:pPr"))
    sid = None
    if ppr is not None:
        ps = ppr.find(qn("w:pStyle"))
        if ps is not None:
            sid = ps.get(qn("w:val"))
    if not sid and "Normal" in styles_by_id:
        sid = "Normal"
    chain = []
    seen = set()
    while sid and sid not in seen and sid in styles_by_id:
        seen.add(sid)
        st = styles_by_id[sid]
        chain.append(st)
        based = st.find(qn("w:basedOn"))
        sid = based.get(qn("w:val")) if based is not None else None
    return chain


def _rpr_font(rpr) -> tuple[str | None, str | None]:
    if rpr is None:
        return None, None
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        return None, None
    cn = rf.get(qn("w:eastAsia"))
    latin = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
    return (cn.strip() if cn else None), (latin.strip() if latin else None)


def _rpr_size_pt(rpr) -> float | None:
    if rpr is None:
        return None
    sz = rpr.find(qn("w:sz"))
    if sz is None:
        return None
    try:
        return round(int(sz.get(qn("w:val"))) / 2.0, 1)
    except (TypeError, ValueError):
        return None


def _rpr_bold(rpr) -> bool | None:
    if rpr is None:
        return None
    b = rpr.find(qn("w:b"))
    if b is None:
        return None
    val = b.get(qn("w:val"))
    if val in ("0", "false", "False"):
        return False
    return True


def _resolve_para_props(p_el, styles_by_id, doc_rpr, doc_ppr) -> dict:
    """解析单个段落的有效排版属性（run > pPr > style chain > docDefaults）。"""
    chain = _style_chain(p_el, styles_by_id)
    ppr_list = []
    ppr = p_el.find(qn("w:pPr"))
    if ppr is not None:
        ppr_list.append(ppr)
    for st in chain:
        sp = st.find(qn("w:pPr"))
        if sp is not None:
            ppr_list.append(sp)
    if doc_ppr is not None:
        ppr_list.append(doc_ppr)

    # 汇总非空 run 的 rPr
    run_rprs = []
    for r in p_el.findall(qn("w:r")):
        t_txt = "".join(t.text or "" for t in r.findall(qn("w:t")))
        if t_txt.strip():
            rpr = r.find(qn("w:rPr"))
            if rpr is not None:
                run_rprs.append(rpr)

    fallback_rprs = []
    if ppr is not None:
        pr = ppr.find(qn("w:rPr"))
        if pr is not None:
            fallback_rprs.append(pr)
    for st in chain:
        sr = st.find(qn("w:rPr"))
        if sr is not None:
            fallback_rprs.append(sr)
    if doc_rpr is not None:
        fallback_rprs.append(doc_rpr)

    cn_c, lat_c, sz_c, bold_c = Counter(), Counter(), Counter(), Counter()
    for rpr in run_rprs:
        cn, lat = _rpr_font(rpr)
        if cn:
            cn_c[cn] += 1
        if lat:
            lat_c[lat] += 1
        sz = _rpr_size_pt(rpr)
        if sz:
            sz_c[sz] += 1
        bd = _rpr_bold(rpr)
        if bd is not None:
            bold_c[bd] += 1

    font_cn = cn_c.most_common(1)[0][0] if cn_c else None
    font_latin = lat_c.most_common(1)[0][0] if lat_c else None
    size_pt = sz_c.most_common(1)[0][0] if sz_c else None
    bold = bold_c.most_common(1)[0][0] if bold_c else None

    for rpr in fallback_rprs:
        cn, lat = _rpr_font(rpr)
        if font_cn is None and cn:
            font_cn = cn
        if font_latin is None and lat:
            font_latin = lat
        if size_pt is None:
            sz = _rpr_size_pt(rpr)
            if sz:
                size_pt = sz
        if bold is None:
            bd = _rpr_bold(rpr)
            if bd is not None:
                bold = bd

    align = None
    line_mode = None
    line_val = None
    indent_chars = None
    for pp in ppr_list:
        if align is None:
            jc = pp.find(qn("w:jc"))
            if jc is not None and jc.get(qn("w:val")):
                align = _ALIGN_MAP.get(jc.get(qn("w:val")).lower())
        if line_mode is None:
            sp = pp.find(qn("w:spacing"))
            if sp is not None and sp.get(qn("w:line")):
                try:
                    raw_line = int(sp.get(qn("w:line")))
                    rule = (sp.get(qn("w:lineRule")) or "auto").lower()
                    if rule == "exact":
                        line_mode = "exact"
                        line_val = round(raw_line / _TWIPS_PER_PT, 1)
                    elif rule == "atleast":
                        line_mode = "atLeast"
                        line_val = round(raw_line / _TWIPS_PER_PT, 1)
                    else:
                        line_mode = "multiple"
                        line_val = round(raw_line / 240.0, 2)
                except (TypeError, ValueError):
                    pass
        if indent_chars is None:
            ind = pp.find(qn("w:ind"))
            if ind is not None:
                fc = ind.get(qn("w:firstLineChars"))
                fl = ind.get(qn("w:firstLine"))
                if fc is not None:
                    try:
                        indent_chars = round(int(fc) / 100.0, 1)
                    except (TypeError, ValueError):
                        pass
                elif fl is not None:
                    try:
                        base_pt = size_pt or 10.5
                        indent_chars = round((int(fl) / _TWIPS_PER_PT) / base_pt, 1)
                    except (TypeError, ValueError):
                        pass

    return {
        "font_cn": font_cn,
        "font_latin": font_latin,
        "size_pt": size_pt,
        "bold": bool(bold) if bold is not None else False,
        "align": align,
        "line_mode": line_mode,
        "line_val": line_val,
        "indent_chars": indent_chars,
    }


def _mode(values):
    vals = [v for v in values if v is not None and v != ""]
    if not vals:
        return None
    return Counter(vals).most_common(1)[0][0]


def infer_from_docx(
    docx_path: Path | str,
    *,
    jid: str,
    name_zh: str = "",
    baseline_id: str = "",
) -> tuple[dict, dict, str]:
    """从样刊/模板 .docx 纯本地反推规则集草稿，返回 (rules, report, evidence_text)。"""
    p = Path(docx_path)
    doc = Document(str(p))
    ir = parse_docx.parse(str(p))
    blocks = [b for b in (ir.get("blocks") or []) if isinstance(b, dict)]
    if not blocks:
        raise RuntimeError("样刊里没有可识别的段落内容，请确认上传的是包含正文与标题的 .docx 文件。")

    styles_by_id, doc_rpr, doc_ppr = _build_style_maps(doc)
    body_paras = list(doc.paragraphs)

    # 将解析出的 IR 块映射回底层段落 XML（按 para_idx 或文本匹配）
    text_to_p = {}
    for para in body_paras:
        t = " ".join((para.text or "").split()).strip()
        if t and t not in text_to_p:
            text_to_p[t] = para._element

    by_type: dict[str, list[dict]] = {}
    all_text_parts = []
    for b in blocks:
        bt = str(b.get("type") or "body")
        txt = " ".join(str(b.get("text") or "").split()).strip()
        if txt:
            all_text_parts.append(txt)
        p_el = None
        p_idx = b.get("para_idx")
        if isinstance(p_idx, int) and 0 <= p_idx < len(body_paras):
            p_el = body_paras[p_idx]._element
        elif txt and txt in text_to_p:
            p_el = text_to_p[txt]
        if p_el is not None:
            props = _resolve_para_props(p_el, styles_by_id, doc_rpr, doc_ppr)
            props["text"] = txt
            by_type.setdefault(bt, []).append(props)

    facts: dict = {}
    ev: dict[str, str] = {}
    ev_lines: list[str] = [f"【样刊 DOCX 纯本地实测报告】源文件：{p.name}（共解析 {len(blocks)} 个内容块）"]

    def record(key: str, value, line: str):
        if value is None or value == "":
            return
        facts[key] = value
        ev[key] = line
        if line not in ev_lines:
            ev_lines.append(line)

    # 1. 页面版心测量
    if doc.sections:
        sec = doc.sections[0]._sectPr
        pg_sz = sec.find(qn("w:pgSz"))
        if pg_sz is not None:
            w_mm = _twips_to_mm(pg_sz.get(qn("w:w")))
            h_mm = _twips_to_mm(pg_sz.get(qn("w:h")))
            ps = _detect_page_size(w_mm, h_mm)
            if ps:
                record("page_size", ps, f"[版心实测] 纸张尺寸 {w_mm}×{h_mm}mm，判定为 {ps}")
        pg_mar = sec.find(qn("w:pgMar"))
        if pg_mar is not None:
            mt = _twips_to_mm(pg_mar.get(qn("w:top")))
            mb = _twips_to_mm(pg_mar.get(qn("w:bottom")))
            ml = _twips_to_mm(pg_mar.get(qn("w:left")))
            mr = _twips_to_mm(pg_mar.get(qn("w:right")))
            if mt is not None:
                record("margin_top_mm", mt, f"[版心实测] 上边距 {mt}mm")
            if mb is not None:
                record("margin_bottom_mm", mb, f"[版心实测] 下边距 {mb}mm")
            if ml is not None:
                record("margin_left_mm", ml, f"[版心实测] 左边距 {ml}mm")
            if mr is not None:
                record("margin_right_mm", mr, f"[版心实测] 右边距 {mr}mm")
        cols = sec.find(qn("w:cols"))
        col_n = 1
        if cols is not None and cols.get(qn("w:num")):
            try:
                col_n = max(1, min(3, int(cols.get(qn("w:num")))))
            except (TypeError, ValueError):
                col_n = 1
        record("columns", col_n, f"[版心实测] 正文分栏数 {col_n} 栏")

    # 2. 语言判定
    joined = " ".join(all_text_parts)
    cjk_n = len(_CJK_RE.findall(joined))
    lang = "zh" if cjk_n >= 20 or cjk_n >= len(joined) * 0.08 else "en"
    record("journal_language", lang, f"[语言实测] 中文字符 {cjk_n} 字，判定刊物语言为 {lang}")

    # 3. 正文版式（取 body 众数）
    body_list = by_type.get("body") or []
    if body_list:
        bf_cn = _mode([x["font_cn"] for x in body_list])
        bf_lat = _mode([x["font_latin"] for x in body_list])
        b_sz = _mode([x["size_pt"] for x in body_list])
        b_ind = _mode([x["indent_chars"] for x in body_list])
        b_al = _mode([x["align"] for x in body_list if x["align"] in ("both", "left")])
        b_lm = _mode([x["line_mode"] for x in body_list])
        b_lv = _mode([x["line_val"] for x in body_list if x["line_mode"] == b_lm]) if b_lm else None
        if bf_cn:
            record("body_font_cn", bf_cn, f"[正文实测] 采样 {len(body_list)} 段，中文字体众数：{bf_cn}")
        if bf_lat:
            record("body_font_latin", bf_lat, f"[正文实测] 采样 {len(body_list)} 段，西文字体众数：{bf_lat}")
        if b_sz:
            record("body_size_pt", b_sz, f"[正文实测] 采样 {len(body_list)} 段，正文字号众数：{b_sz}pt")
        if b_ind is not None and 0 <= b_ind <= 4:
            record("body_indent_chars", b_ind, f"[正文实测] 首行缩进众数：{b_ind} 字符")
        if b_al:
            record("body_align", b_al, f"[正文实测] 正文对齐方式：{b_al}")
        if b_lm and b_lv:
            record("body_line_mode", b_lm, f"[正文实测] 行距模式：{b_lm}，行距值：{b_lv}")
            record("body_line_value", b_lv, f"[正文实测] 行距模式：{b_lm}，行距值：{b_lv}")

    # 4. 题名与摘要
    title_list = by_type.get("title") or []
    if title_list:
        t0 = title_list[0]
        if t0["font_cn"]:
            record("title_font_cn", t0["font_cn"], f"[标题实测] 中文标题字体：{t0['font_cn']}")
        if t0["size_pt"]:
            record("title_size_pt", t0["size_pt"], f"[标题实测] 中文标题字号：{t0['size_pt']}pt")
        record("title_bold", bool(t0["bold"]), f"[标题实测] 中文标题加粗：{'是' if t0['bold'] else '否'}")

    abs_list = by_type.get("abstract") or []
    if abs_list:
        af = _mode([x["font_cn"] for x in abs_list])
        asz = _mode([x["size_pt"] for x in abs_list])
        if af:
            record("abstract_font_cn", af, f"[摘要实测] 中文摘要字体：{af}")
        if asz:
            record("abstract_size_pt", asz, f"[摘要实测] 中文摘要字号：{asz}pt")

    en_t = by_type.get("english_title") or []
    if en_t:
        if en_t[0]["size_pt"]:
            record("title_en_size_pt", en_t[0]["size_pt"], f"[英文标题实测] 字号：{en_t[0]['size_pt']}pt")
        record("title_en_bold", bool(en_t[0]["bold"]), f"[英文标题实测] 加粗：{'是' if en_t[0]['bold'] else '否'}")

    # 5. 标题体系与一级标题样式
    h1_list = by_type.get("heading1") or []
    h2_list = by_type.get("heading2") or []
    h3_list = by_type.get("heading3") or []
    max_lv = 3 if h3_list else (2 if h2_list else (1 if h1_list else 0))
    if max_lv:
        record("heading_max_level", max_lv, f"[标题体系实测] 检测到最高 {max_lv} 级标题")
    if h1_list:
        h1_texts = [x["text"] for x in h1_list]
        cn_hits = sum(1 for t in h1_texts if _CN_H1_RE.match(t))
        ar_hits = sum(1 for t in h1_texts if _ARABIC_H1_RE.match(t))
        if cn_hits >= ar_hits and cn_hits > 0:
            record("heading_numbering", "cn-hierarchical", f"[标题体系实测] 一级标题采用中文层级编号（如 {h1_texts[0][:16]}）")
        elif ar_hits > 0:
            record("heading_numbering", "arabic", f"[标题体系实测] 一级标题采用阿拉伯数字编号（如 {h1_texts[0][:16]}）")
        hf = _mode([x["font_cn"] for x in h1_list])
        hsz = _mode([x["size_pt"] for x in h1_list])
        hbd = _mode([x["bold"] for x in h1_list])
        hal = _mode([x["align"] for x in h1_list if x["align"] in ("center", "left")])
        if hf:
            record("heading_level1_font", hf, f"[一级标题实测] 字体：{hf}")
        if hsz:
            record("heading_level1_size", hsz, f"[一级标题实测] 字号：{hsz}pt")
        if hbd is not None:
            record("heading_level1_bold", bool(hbd), f"[一级标题实测] 加粗：{'是' if hbd else '否'}")
        if hal:
            record("heading_level1_align", hal, f"[一级标题实测] 对齐：{hal}")

    # 6. 表题与图题
    tc_list = by_type.get("table_caption") or []
    if tc_list:
        tf = _mode([x["font_cn"] for x in tc_list])
        tsz = _mode([x["size_pt"] for x in tc_list])
        if tf:
            record("table_caption_font", tf, f"[表题实测] 字体：{tf}")
        if tsz:
            record("table_caption_size", tsz, f"[表题实测] 字号：{tsz}pt")

    fc_list = by_type.get("figure_caption") or []
    if fc_list:
        ff = _mode([x["font_cn"] for x in fc_list])
        fsz = _mode([x["size_pt"] for x in fc_list])
        if ff:
            record("figure_caption_font", ff, f"[图题实测] 字体：{ff}")
        if fsz:
            record("figure_caption_size", fsz, f"[图题实测] 字号：{fsz}pt")

    # 7. 引文体系判定
    body_text = "\n".join(x["text"] for x in body_list)
    num_cites = len(_BRACKET_CITE_RE.findall(body_text))
    ay_cites = len(_AY_CITE_RE.findall(body_text))
    if num_cites > 0 or ay_cites > 0:
        csys = "numbered" if num_cites >= ay_cites else "author-year"
        record(
            "citation_system",
            csys,
            f"[引文实测] 顺序编码命中 {num_cites} 处、作者-年份命中 {ay_cites} 处，判定为 {csys}",
        )

    evidence_text = "\n".join(ev_lines)
    if not baseline_id:
        baseline_id = extract_journal.recommend_baseline(evidence_text) or ""

    rules, report = extract_journal.build(
        facts,
        ev,
        evidence_text,
        jid=jid,
        name_zh=name_zh or p.stem,
        source=p.name,
        meta={"method": "sample_docx", "blocks_sampled": len(blocks)},
        manual=False,
        baseline_id=baseline_id,
    )
    report["facts"] = facts
    report["evidence"] = ev
    rules.setdefault("verification", {})["authority"] = "template"
    rules["verification"].setdefault("extraction", {})["method"] = "sample_docx"
    return rules, report, evidence_text


# 版式尺寸/字体类事实优先信任样刊 XML 实测；字数/声明/引文制度/匿名政策优先信任稿约原文
_LAYOUT_PRIORITY_KEYS = frozenset({
    "page_size", "margin_top_mm", "margin_bottom_mm", "margin_left_mm", "margin_right_mm",
    "columns", "body_font_cn", "body_font_latin", "body_size_pt", "body_indent_chars",
    "body_align", "body_line_mode", "body_line_value",
    "title_font_cn", "title_size_pt", "title_bold",
    "abstract_font_cn", "abstract_size_pt", "title_en_size_pt", "title_en_bold",
    "heading_level1_font", "heading_level1_size", "heading_level1_bold", "heading_level1_align",
    "table_caption_font", "table_caption_size", "figure_caption_font", "figure_caption_size",
})


def infer_hybrid(
    sample_docx: Path | str,
    guide_source: Path | str,
    *,
    jid: str,
    name_zh: str = "",
    baseline_id: str = "",
    cfg=None,
    log=None,
) -> tuple[dict, dict, str]:
    """样刊 DOCX 实测 + 稿约 AI 抽取双源融合建库。

    - 版式几何/字体/字号/行距优先采信样刊 XML 实测（零幻觉）；
    - 字数上限、摘要/关键词要求、匿名审查政策、引文制度等优先采信稿约抽取；
    - 两源在同一键上数值冲突时记录到 report['conflicts'] 并在复核证据中标红提示。
    """
    sample_p = Path(sample_docx)
    guide_p = Path(guide_source)

    # 1. 纯本地样刊 XML 实测
    s_rules, s_report, s_ev_text = infer_from_docx(
        sample_p, jid=jid, name_zh=name_zh, baseline_id=baseline_id
    )
    s_facts = dict((s_report or {}).get("facts") or {})
    s_ev = dict((s_report or {}).get("evidence") or {})

    # 2. 稿约读取 + AI 抽取（若 AI 不可用则退化为仅读取稿约文本附作证据）
    g_text, g_meta = extract_journal.read_source(guide_p)
    g_facts: dict = {}
    g_ev: dict = {}
    try:
        import ai_assist
        eff_cfg = cfg or ai_assist.load_config()
        if ai_assist.available(eff_cfg):
            g_facts, g_ev, _g_notes, _g_raw = extract_journal.ai_facts(g_text, eff_cfg, log=log)
    except Exception:  # noqa: BLE001
        g_facts, g_ev = {}, {}

    # 3. 双源融合与冲突标注
    merged_facts: dict = {}
    merged_ev: dict[str, str] = {}
    conflicts: list[dict] = []

    all_keys = list(dict.fromkeys(list(s_facts.keys()) + list(g_facts.keys())))
    for k in all_keys:
        in_s = k in s_facts and s_facts[k] not in (None, "")
        in_g = k in g_facts and g_facts[k] not in (None, "")
        if in_s and in_g:
            sv, gv = s_facts[k], g_facts[k]
            if sv == gv:
                merged_facts[k] = sv
                merged_ev[k] = f"[双源一致] 样刊：{s_ev.get(k, sv)} | 稿约：{g_ev.get(k, gv)}"
            elif k in _LAYOUT_PRIORITY_KEYS:
                merged_facts[k] = sv
                merged_ev[k] = f"[冲突·采信样刊实测] 样刊={sv} vs 稿约={gv}（{s_ev.get(k, '')}）"
                conflicts.append({"key": k, "sample": sv, "guide": gv, "chosen": "sample"})
            else:
                merged_facts[k] = gv
                merged_ev[k] = f"[冲突·采信稿约规定] 稿约={gv} vs 样刊={sv}（{g_ev.get(k, '')}）"
                conflicts.append({"key": k, "sample": sv, "guide": gv, "chosen": "guide"})
        elif in_s:
            merged_facts[k] = s_facts[k]
            merged_ev[k] = str(s_ev.get(k) or f"[样刊实测] {s_facts[k]}")
        elif in_g:
            merged_facts[k] = g_facts[k]
            merged_ev[k] = str(g_ev.get(k) or f"[稿约抽取] {g_facts[k]}")

    combined_text = (
        s_ev_text
        + "\n\n【双源融合摘要】\n"
        + f"样刊实测 {len(s_facts)} 项，稿约抽取 {len(g_facts)} 项，发现冲突 {len(conflicts)} 项。\n"
        + (
            "\n".join(
                f"  - 冲突 {c['key']}：样刊={c['sample']} vs 稿约={c['guide']}（已采信 {c['chosen']}）"
                for c in conflicts
            )
            + "\n"
            if conflicts else ""
        )
        + "\n【稿约原文摘录】\n"
        + g_text[:6000]
    )

    if not baseline_id:
        baseline_id = extract_journal.recommend_baseline(combined_text) or ""

    rules, report = extract_journal.build(
        merged_facts,
        merged_ev,
        combined_text,
        jid=jid,
        name_zh=name_zh or sample_p.stem,
        source=f"{sample_p.name} + {guide_p.name}",
        meta={
            "method": "hybrid_docx_and_guide",
            "sample_facts": len(s_facts),
            "guide_facts": len(g_facts),
            "conflicts": conflicts,
            "guide_meta": g_meta,
        },
        manual=False,
        baseline_id=baseline_id,
    )
    report["conflicts"] = conflicts
    report["facts"] = merged_facts
    report["evidence"] = merged_ev
    rules.setdefault("verification", {})["authority"] = "hybrid"
    rules["verification"].setdefault("extraction", {})["method"] = "hybrid_docx_and_guide"
    return rules, report, combined_text
