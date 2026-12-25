"""把稿件 IR 与目标期刊规则集对撞，生成投稿合规体检报告（HTML）。

这是产品的入口功能：先告诉作者"这篇稿子投这本刊缺什么"，
再谈自动重排。所有结论只出报告，不修改稿件。

用法：python tools/compliance_report.py <ir.json> <ruleset.json> -o report.html
"""

import argparse
import html
import json
import re
import sys
from pathlib import Path

# embeddable Python（_pth 模式）不会把脚本所在目录放进 sys.path——
# 这是它和常规解释器唯一的行为差异，绿色包里所有同目录 import 都会
# 因此失败。显式挂上，两种启动方式行为一致。
sys.path.insert(0, str(Path(__file__).resolve().parent))

import render_compliance

# 期刊 block 类型 → IR block 类型的映射
NEED_MAP = {
    "title": {"title", "front_matter", "english_title"},
    "authors": {"authors"},
    "affiliations": {"affiliations"},
    "abstract": {"abstract", "english_abstract"},
    "keywords": {"keywords", "english_keywords"},
    "classification_code": {"classification"},
    "document_code": {"classification"},
    "body": {"body"},
    "references": {"references_heading", "reference_item"},
    "appendix": {"appendix_heading"},
    "acknowledgement": {"table_note"},
}

LABEL = {
    "title": "标题", "subtitle": "副标题", "authors": "作者", "affiliations": "单位",
    "corresponding_author": "通讯作者",
    "abstract": "摘要", "keywords": "关键词", "classification_code": "分类号",
    "document_code": "文献标识码", "article_number": "文章编号", "body": "正文",
    "references": "参考文献", "appendix": "附录", "acknowledgement": "致谢",
    "data_availability": "数据可得性", "conflict_of_interest": "利益冲突声明",
    "highlights": "Highlights", "received_date": "收稿日期",
}

# 规则集 limits.total.scope 是各刊投稿须知的原话（「正文」「全文」「全文（含图表）」）。
# 已认识的写法映射到统计过滤：声明「正文」就只数正文块，全文类数全部块；
# 没认出的写法一律保守按全文计，由 check() 在报告里注明回退——
# 绝不把全文数字偷偷对到正文上限上（那会出假超限判决）。
# 「正文（含字符）」是 cjwt 的写法，语义就是正文，不是「正文+字符数」；
# 认出来才不会再退回全文口径，把参考文献和表格算进正文上限。
SCOPE_FILTER = {"正文": "body", "正文（含字符）": "body",
                "全文": "all", "全文（含图表）": "all"}

# 可附录化候选的门槛（B 口径：中文字符 + 英文单词）。只用于「定位」——
# 报告给出「若把这张表移入附录，正文可减少约 N 字」的估算，绝不代搬、代删。
APPENDIX_TABLE_MIN = 500

# 这些不是作者能补的（由编辑部编号或按刊物体例给定），不当成待办派给作者。
# received_date 是编辑部收稿时盖的日期，不是作者能在稿件里补的内容；
# 把它算成「缺必备项」会让 ciejournal 永远停在「还差 1 项」。
NON_ACTIONABLE = {"article_number", "document_code", "received_date"}

# 这些要件按刊要求是「另附文件」，不写进正文：报告里标「另附」，
# 既不判缺、也不派给作者当正文待办（Highlights 是典型：Elsevier 要单独上传）。
EXTERNAL_BLOCKS = {"highlights"}

# 这些要件由网页补录页收集、不落成 IR 块：通讯作者在 jae/jde 只进首页脚注
# 或作者页，解析器从不产出 corresponding_author 类型。报告若按 IR 判缺，
# 用户填完补录、成品也带了通讯作者，triage 仍会一直写「缺」，与交付口径
# 打架。报告标「补录」并单列说明，Web 端仍按 rows_raw 要求确实填了才放行。
DETAIL_BLOCKS = {"corresponding_author"}

# ---- 必备声明（规则集 statements）----
# 23 本刊都声明了这一项，但报告里从来没有出现过。作者不会知道
# 「这本刊要 AI 使用声明」「那本刊投稿即视为签版权转让」。
STATEMENT_LABELS = {
    "copyright_transfer": "版权转让协议",
    "conflict_of_interest": "利益冲突声明",
    "data_availability": "数据可得性声明",
    "ai_declaration": "AI 使用声明",
    "originality": "原创性声明",
    "confidentiality": "保密审查",
}

# 只用来判断"稿件里提到过没有"。命中不代表格式合规，未命中也不代表一定缺失——
# 有些声明是投稿系统里单独勾选的，不在正文里。
# 英文稿与双语稿同样要认：只按中文词找，英文稿的每一条声明都会判「未检出」，
# 报告就把这些全派成了待办。英文一律忽略大小写匹配（见 check）。
# originality 不收单字 original："original data" 这类写法在英文正文里太常见，
# 收进来等于把每条英文稿都判成「已声明」。
STATEMENT_PATTERNS = {
    "copyright_transfer": r"版权|著作权|转让协议|copyright",
    "conflict_of_interest": (r"利益冲突|作者声明|无利益"
                             r"|conflict\s+of\s+interest|competing\s+interests?"
                             r"|declaration\s+of\s+(?:competing\s+)?interests?"),
    "data_availability": (r"数据可得|数据可用|数据获取|数据和代码|数据与代码"
                          r"|data\s+availability|data\s+(?:are|is)\s+available"),
    "ai_declaration": (r"AI\s*使用|人工智能使用|生成式|ChatGPT|大模型|AI\s*辅助"
                       r"|generative\s+AI|large\s+language\s+models?"
                       r"|\bAI\s+(?:use|usage|assistance|assisted|tools?)\b"),
    "originality": (r"原创|未曾发表|未公开发表|一稿多投"
                    r"|originality|original\s+(?:work|research|article|manuscript)"
                    r"|not\s+(?:been\s+)?published|duplicate\s+(?:publication|submission)"),
    "confidentiality": r"保密审查|涉密|confidentiality|confidential",
}

# 前置区在 IR 里统一是 front_matter，没有细分角色；
# 这里用机构名特征把"作者行"和"单位行"区分开，避免把署名判成缺失。
# 英文单位行同样要认：只认中文机构词时，英文单位会被当成作者行，
# 「作者」「单位」两行一起判错。英文词按词边界匹配，忽略大小写。
ORG = re.compile(
    r"(大学|学院|研究院|研究所|学校|中心|实验室|集团|公司|银行|医院|系)"
    r"|\b(?:University|Institute|College|School|Academy|Bank|Center|Centre"
    r"|Laboratory|Department|Hospital|Corporation|Company|Group)\b",
    re.IGNORECASE)

# 英文要件单独一套，不能与中文混判：只补了英文摘要不等于中文摘要存在
NEED_MAP_EN = {
    "title": {"english_title"},
    "authors": {"english_authors"},
    "affiliations": {"english_affiliations"},
    "abstract": {"english_abstract"},
    "keywords": {"english_keywords"},
    "body": {"body"},
    "references": {"references_heading", "reference_item"},
}


def count_words(blocks, scope="all"):
    """按 scope 统计三种口径。'body' 只数正文块，其余数全部有文字的块，
    表格块本身没有 text 键，表内文字在 parse_docx 存的 cells 里——声明
    「全文（含图表）」的刊必须把表格内文字算进去，否则标注与计算自相矛盾；
    取值来自规则集 limits.total.scope 经 SCOPE_FILTER 归一后的结果。"""
    if scope == "body":
        texts = [b.get("text", "") for b in blocks if b.get("type", "") == "body"]
    else:
        texts = []
        for b in blocks:
            if b.get("text"):
                texts.append(b["text"])
            elif b.get("cells"):
                texts.append("".join(b["cells"]))
    joined = "".join(texts)
    no_space = re.sub(r"\s", "", joined)
    cn_chars = len(re.findall(r"[\u4e00-\u9fff]", joined))
    en_words = len(re.findall(r"[A-Za-z][A-Za-z'-]*", joined))
    return {
        "A": len(no_space),
        "B": cn_chars + en_words,
        "C": len(joined),
        "cn": cn_chars,
        "en": en_words,
    }


def measure(text, metric):
    """按期刊声明的口径量一段文字。metric 取值见规则集 limits.*.metric。"""
    text = text or ""
    if metric == "chars_cn":
        return len(re.findall(r"[\u4e00-\u9fff]", text))
    if metric == "words_en":
        return len(re.findall(r"[A-Za-z][A-Za-z'-]*", text))
    if metric == "A":
        return len(re.sub(r"\s", "", text))
    if metric == "C":
        return len(text)
    return len(re.findall(r"[\u4e00-\u9fff]", text)) + len(re.findall(r"[A-Za-z][A-Za-z'-]*", text))


# C 档仅报告：正文匿名审稿泄露风险扫描模式（绝不修改正文，只定位提示）
ANON_RISK_PATTERNS = (
    ("基金/资助信息", re.compile(
        r"国家自然科学基金|国家社会科学基金|教育部人文社会科学|中国博士后科学基金"
        r"|本文受[^。；\n]{0,24}资助|资助项目|项目批准号|基金项目"
        r"|\b(?:NSFC|Grant\s+No\.?|Project\s+No\.?|supported\s+by\s+the\s+National)\b",
        re.IGNORECASE)),
    ("致谢与个人感谢", re.compile(
        r"^(?:致\s*谢|鸣\s*谢|Acknowledgements?)\b|感谢[^。；\n]{1,18}(?:教授|老师|博士|同学|审稿专家)"
        r"|作者感谢|特别感谢",
        re.IGNORECASE)),
    ("第一人称自引暴露", re.compile(
        r"(?:笔者|作者)(?:前期|先前|此前|之前|已有)(?:研究|论文|工作|成果)"
        r"|(?:笔者|作者)曾在|在(?:笔者|作者)的另一篇"
        r"|\b(?:our\s+previous\s+(?:work|study|paper)|we\s+previously\s+(?:showed|found|demonstrated))\b",
        re.IGNORECASE)),
    ("联系方式/主页残留", re.compile(
        r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
        r"|orcid\.org/\d{4}-\d{4}|github\.com/[A-Za-z0-9_-]+",
        re.IGNORECASE)),
    ("机构/身份自称", re.compile(
        r"本文作者(?:来自|就职于|系|为)|本课题组|作者单位\s*[:：]",
        re.IGNORECASE)),
)


def scan_anonymity_risks(ir_blocks, limit=20):
    """扫描正文/脚注/表注/附录中的双盲审稿身份泄露风险（C 档仅报告，零改字）。"""
    skip_types = {"front_matter", "authors", "affiliations", "english_authors",
                  "english_affiliations", "reference_item", "references_heading", "table"}
    risks = []
    seen = set()
    for i, b in enumerate(ir_blocks or []):
        if not isinstance(b, dict):
            continue
        btype = b.get("type", "")
        if btype in skip_types:
            continue
        text = (b.get("text") or "").strip()
        if not text:
            continue
        idx = b.get("idx", i + 1)
        for kind, pat in ANON_RISK_PATTERNS:
            m = pat.search(text)
            if not m:
                continue
            key = (idx, kind)
            if key in seen:
                continue
            seen.add(key)
            start = max(0, m.start() - 16)
            end = min(len(text), m.end() + 24)
            snippet = ("…" if start > 0 else "") + text[start:end] + ("…" if end < len(text) else "")
            risks.append({"idx": idx, "type": btype, "kind": kind, "snippet": snippet})
            if len(risks) >= limit:
                return risks
    return risks


def detect_citation_style(ir):
    # 块可能整条不是对象（COMPNOND）：跳过，判定基于其余块照常给出
    refs = [b.get("text", "") for b in ir["blocks"]
            if isinstance(b, dict) and b.get("type", "") == "reference_item"]
    if not refs:
        return None, 0
    numbered = sum(1 for r in refs if re.match(r"^\[\d+\]", r))
    return ("numbered" if numbered > len(refs) / 2 else "author-year"), len(refs)


def _need(container, key, what):
    """取必需键；缺失时给出人话说明，而不是让 KeyError 冒成一屏 traceback。"""
    if not isinstance(container, dict) or container.get(key) is None:
        raise ValueError(f"{what}缺少必需键「{key}」——不是有效的数据结构，无法继续体检")
    return container[key]


def check(ir, rules):
    rows = []
    rows_raw = []
    ir_blocks = _need(ir, "blocks", "稿件 IR")
    rules_blocks = _need(rules, "blocks", "规则集")
    # 缺 type 键的块不能冒 KeyError（坏文件隔离覆盖不到的同类残留）：
    # 按未知类型处理，并把缺在哪份数据的第几块记进 warnings 点名。
    warnings = []

    def _typed(blocks, what):
        out = []
        for i, b in enumerate(blocks):
            if not isinstance(b, dict):
                # 非 dict 元素（坏文件里出过字符串）同样不能崩：取值处的
                # b.get/b["type"] 会冒 AttributeError/TypeError——跳过并
                # 点名，判定基于打了折扣的输入照常给出（COMPNOND）。
                warnings.append(f"{what}第 {i + 1} 块不是对象"
                                f"（{type(b).__name__}），已跳过")
                continue
            if not b.get("type"):
                warnings.append(f"{what}第 {i + 1} 块缺 type 键，按未知类型处理")
                b = {**b, "type": ""}
            out.append(b)
        return out

    ir_blocks = _typed(ir_blocks, "稿件 IR ")
    rules_blocks = _typed(rules_blocks, "规则集 ")
    cite_cfg = _need(rules, "citation", "规则集")
    want = _need(cite_cfg, "system", "规则集 citation")
    present = {b.get("type", "") for b in ir_blocks}

    fm = [b.get("text", "") for b in ir_blocks if b["type"] == "front_matter"]
    has_org = any(ORG.search(t) for t in fm)
    has_author = any(not ORG.search(t) and not t.strip().startswith(("——", "—", "-"))
                     for t in fm[1:])
    # 分类号常有中英两套，必须按语言分别判断
    cls_zh = any(b["type"] == "classification" and (b.get("lang") or "zh") != "en"
                 for b in ir_blocks)
    cls_en = any(b["type"] == "classification" and b.get("lang") == "en"
                 for b in ir_blocks)

    external = set()
    detail = set()
    for blk in rules_blocks:
        t = blk.get("type", "")
        lang = blk.get("lang")
        if t == "classification_code":
            ok = cls_en if lang == "en" else cls_zh
        elif lang == "en":
            ok = bool(present & NEED_MAP_EN.get(t, {t}))
        elif t == "title":
            ok = "front_matter" in present
        elif t == "abstract":
            ok = "abstract" in present
        elif t == "keywords":
            ok = "keywords" in present
        elif t == "authors":
            ok = has_author
        elif t == "affiliations":
            ok = has_org
        else:
            ok = bool(present & NEED_MAP.get(t, {t}))
        name = LABEL.get(t, t) + (f"（{lang}）" if lang else "")
        req = blk.get("required", False)
        if t in DETAIL_BLOCKS and not ok:
            # 补录页收集的项不落 IR 块：稿件里永远查不到，但也不能算缺件。
            rows.append((name, "补录", req))
            detail.add((t, lang))
        elif t in EXTERNAL_BLOCKS and not ok:
            # 另附文件（Highlights）本就不写进正文：稿件里没有不是缺件，
            # 标「另附」而不是「缺」，既不进待办也不计入「还差几项」。
            rows.append((name, "另附", req))
            external.add((t, lang))
        else:
            rows.append((name, "有" if ok else "缺", req))
        # 原始行供 Web 端生成补录表单：网页需要知道类型与语言，而不只是中文标签。
        # 保持五元组：ok 仍是布尔，「另附」「补录」只是展示口径，不是待补的缺件。
        rows_raw.append((t, lang, name, ok, req))

    limits = rules.get("limits", {})
    total = limits.get("total", {})
    metric = total.get("metric")
    # 总字数下限有两种登记位置：cjyj 写在 limits.total.min，cmjj 写在
    # limits.total_min；两个都认，读不到才算该刊没设下限。
    total_lo = total.get("min") or total.get("total_min") or limits.get("total_min")
    total_hi = total.get("value")
    # 总字数按规则集声明的 scope 过滤后再对上限：声明「正文」只数正文块，
    # 声明「全文」数全部块；写法未识别或未声明时保守按全文计，并在报告注明。
    # 标注的统计范围必须与实际参与统计的块一致，否则计数与口径自相矛盾。
    raw_scope = (total.get("scope") or "").strip()
    eff_scope = SCOPE_FILTER.get(raw_scope, "all")
    scope_note = ""
    if raw_scope not in SCOPE_FILTER:
        scope_note = (f"规则集声明为「{raw_scope}」，写法未识别，按全文口径统计"
                      if raw_scope else "规则集未声明统计范围，按全文口径统计")
    words = count_words(ir_blocks, scope=eff_scope)
    w_res = []
    for key, label in (("A", "字符数（不计空格）"), ("B", "中文字符 + 英文单词"), ("C", "字符数（计空格）")):
        val = words[key]
        mark = ""
        if metric == key and (total_hi or total_lo):
            # 区间型总字数（下限 + 上限）必须两头都标：只报上限，
            # 「不接受短文」的刊在报告里等于没有下限。
            bits = []
            if total_hi:
                over = val - total_hi
                if over > 0:
                    bits.append(f"上限 {total_hi:,}，超出 {over:,}")
                elif total_lo and val < total_lo:
                    # 低于下限时不再说「余量」，否则读起来像已经合规
                    bits.append(f"上限 {total_hi:,}")
                else:
                    bits.append(f"上限 {total_hi:,}，余量 {-over:,}")
            if total_lo:
                under = total_lo - val
                bits.append(f"下限 {total_lo:,}"
                            + (f"，低于 {under:,}" if under > 0 else ""))
            mark = "｜" + "；".join(bits)
        w_res.append((label, f"{val:,}{mark}"))

    total_info = None
    if metric and (total_hi or total_lo):
        actual = words.get(metric, 0)
        total_info = {"metric": metric, "value": total_hi, "lo": total_lo, "actual": actual,
                      "over": actual - total_hi if total_hi else 0,
                      "under": max(0, total_lo - actual) if total_lo else 0,
                      "scope": raw_scope,
                      "scope_label": "正文" if eff_scope == "body" else "全文",
                      "scope_note": scope_note,
                      "note": total.get("note", ""), "strict": total.get("strict", False)}

    lim_abs = limits.get("abstract") or {}
    abstract_info = None
    abs_lo = lim_abs.get("min")
    abs_hi = lim_abs.get("max") or lim_abs.get("value")
    if abs_lo or abs_hi:
        abs_text = "".join(b.get("text", "") for b in ir_blocks if b["type"] == "abstract")
        actual = measure(abs_text, lim_abs.get("metric", "chars_cn"))
        abstract_info = {"lo": abs_lo, "hi": abs_hi, "value": abs_hi, "actual": actual,
                         "over": max(0, actual - abs_hi) if abs_hi else 0,
                         "under": max(0, abs_lo - actual) if abs_lo else 0,
                         "note": lim_abs.get("note", ""),
                         "strict": lim_abs.get("strict", False), "found": bool(abs_text)}

    # 关键词条数：须知写的是「3–5 个」，多半是硬性要求，但增减关键词属于改内容，
    # 只能报给作者，工具不替他删词也不替他补词
    lim_kw = limits.get("keywords") or {}
    keywords_info = None
    if lim_kw.get("min") or lim_kw.get("max"):
        kw_text = "".join(b.get("text", "") for b in ir_blocks if b["type"] == "keywords")
        body = kw_text.split("：", 1)[-1] if "：" in kw_text else kw_text
        count = len([x for x in re.split(r"[；;、,，\s\u3000]+", body) if x.strip()])
        keywords_info = {"min": lim_kw.get("min"), "max": lim_kw.get("max"),
                         "count": count, "found": bool(kw_text.strip())}

    # 标题字数：少数刊有明文限制（如国际金融研究 20 字）。
    # 键名有两种写法：title_chars_max（多数刊）与 title_max_chars（cjwt）。
    lim_title = limits.get("title_chars_max") or limits.get("title_max_chars")
    title_info = None
    if lim_title:
        title_text = next((b.get("text", "") for b in ir_blocks
                           if b.get("type") == "front_matter"), "")
        n_title = measure(title_text, "chars_cn")
        title_info = {"max": lim_title, "actual": n_title,
                      "over": max(0, n_title - lim_title), "found": bool(title_text)}

    style, nrefs = detect_citation_style(ir)
    cite_ok = style == want if style else None

    # 匿名要求：多数中文经管期刊明确要求正文匿名（会计研究更是「否则直接退稿」）。
    # 这是信息层面的判断，不改稿件，只在报告里点名，措辞与「格式不合规」区分。
    sub = rules.get("submission") or {}
    anon_req = bool(sub.get("anonymous"))
    identity_lines = [t.strip() for t in fm[1:]
                      if t.strip() and not t.strip().startswith(("——", "—", "-"))]
    anon = {"required": anon_req, "lines": identity_lines[:3], "count": len(identity_lines)}

    # 必备声明：规则集 statements 逐条列出。只判断"稿件里提到过没有"，
    # 不判断是否合规——版权转让这类常在投稿系统里单独勾选，正文本来就不会有。
    st_conf = rules.get("statements") or {}
    all_text = "\n".join(b.get("text") or "" for b in ir_blocks)
    statements = []
    for key, conf in st_conf.items():
        conf = conf if isinstance(conf, dict) else {}
        pat = STATEMENT_PATTERNS.get(key)
        statements.append({
            "key": key,
            "label": STATEMENT_LABELS.get(key, key),
            "required": bool(conf.get("required")),
            "note": conf.get("note", ""),
            "found": bool(pat and re.search(pat, all_text, re.IGNORECASE)),
        })
    statements.sort(key=lambda s: (not s["required"], s["label"]))

    # 分节字数：帮作者定位"哪一节最占篇幅"，属定位信息，不是改写建议。
    # 同时记下该节的 A/B/C 三口径，报告用同一套数字画占比条与摘要句。
    sections = []
    cur = None
    for b in ir_blocks:
        if b["type"] == "heading1":
            title = re.sub(r"^[一二三四五六七八九十]{1,3}\s*[、.．]\s*", "", b.get("text", "")).strip()
            if re.search(r"[\u4e00-\u9fff]", title):
                title = re.sub(r"\s+", "", title)
            cur = {"title": title or b.get("text", ""), "words": 0, "tables": 0, "figures": 0,
                   "A": 0, "C": 0}
            sections.append(cur)
        elif cur is not None:
            if b["type"] == "body":
                s = b.get("text", "")
                cur["words"] += (len(re.findall(r"[\u4e00-\u9fff]", s))
                                 + len(re.findall(r"[A-Za-z][A-Za-z'-]*", s)))
                cur["A"] += len(re.sub(r"\s", "", s))
                cur["C"] += len(s)
            elif b["type"] == "table":
                cur["tables"] += 1
            elif b["type"] == "figure":
                cur["figures"] += 1

    # 可附录化候选：只统计、只估算，不搬动任何表、不改一个字（§5.3）。
    # 门槛按 B 口径（中文字符 + 英文单词）500 字：小表搬走省不了多少篇幅，
    # 全列出来只会把真正的候选淹没。候选按字数从大到小排。
    appendix = []
    table_no = 0
    for i, b in enumerate(ir_blocks):
        if b.get("type") != "table":
            continue
        table_no += 1
        text = "".join(b.get("cells") or [])
        counts = count_words([{"text": text}], "all")
        if counts["B"] < APPENDIX_TABLE_MIN:
            continue
        caption = ""
        j = i - 1
        while j >= 0 and ir_blocks[j].get("type") in ("table_caption", "table_note"):
            if ir_blocks[j].get("type") == "table_caption" and not caption:
                caption = (ir_blocks[j].get("text") or "").strip()
            j -= 1
        appendix.append({
            "label": caption or f"第 {table_no} 个表",
            "rows": b.get("n_rows") or 0,
            "cols": b.get("n_cols") or 0,
            "A": counts["A"], "B": counts["B"], "C": counts["C"],
        })
    appendix.sort(key=lambda x: -x["B"])

    return {
        "rows": rows,
        "rows_raw": rows_raw,
        # 判为「另附」的 (type, lang)：Highlights 这类要单独上传、不写进正文的要件。
        # 报告据此出说明行，调用方也不会把它当成缺件。
        "external": external,
        # 判为「补录」的 (type, lang)：通讯作者这类由网页表单收集、不落 IR 的项。
        "detail": detail,
        # 数据本身可疑之处的点名（块缺 type 键这类，COMPSUB）——工具不崩，
        # 但读报告的人要知道判定是在打了折扣的输入上做出的
        "warnings": warnings,
        "words": w_res,
        # 本次统计实际用的口径与规则集原话：「统计范围」一格必须照实展示，
        # 没声明总字数上限时数字照常统计，标注也不能与计算相反
        "words_scope": eff_scope,
        "words_scope_declared": raw_scope,
        "words_scope_note": scope_note,
        "sections": sections,
        "appendix_candidates": appendix,
        "appendix_threshold": APPENDIX_TABLE_MIN,
        "total_limit": total_info,
        "abstract_limit": abstract_info,
        "keywords_limit": keywords_info,
        "title_limit": title_info,
        "citation": {"actual": style, "want": want, "ok": cite_ok, "n": nrefs},
        "anonymous": anon,
        "anonymity_risks": scan_anonymity_risks(ir_blocks),
        "statements": statements,
        "tables": sum(1 for b in ir_blocks if b["type"] == "table"),
        "figures": sum(1 for b in ir_blocks if b["type"] == "figure"),
        "equations_text": sum(1 for b in ir_blocks
                              if b["type"] in ("equation_pseudo_table",) or
                              (b["type"] == "body" and re.match(r"^[a-zA-Z_]+\s*=\s*\S+（\d+）$", b.get("text", "")))),
        "equations_omml": sum(1 for b in ir_blocks if b["type"] == "equation"),
    }


def render(ir, rules, res):
    """将 check() 结果渲染为投稿体检 HTML（实现在 tools/render_compliance.py）。"""
    return render_compliance.render(
        ir,
        rules,
        res,
        non_actionable=NON_ACTIONABLE,
        external_blocks=EXTERNAL_BLOCKS,
        detail_blocks=DETAIL_BLOCKS,
        scope_filter=SCOPE_FILTER,
        appendix_table_min=APPENDIX_TABLE_MIN,
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ir")
    ap.add_argument("ruleset")
    ap.add_argument("-o", "--out", required=True)
    a = ap.parse_args()

    parsed = {}
    for label, path in (("稿件 IR", a.ir), ("规则集", a.ruleset)):
        try:
            parsed[label] = json.loads(Path(path).read_text(encoding="utf-8"))
        except Exception as e:  # noqa: BLE001 —— 坏文件点名报错，不甩原始 traceback
            print(f"失败：文件 {path}（{label}）：{type(e).__name__}: {e}", file=sys.stderr)
            return 1
    ir, rules = parsed["稿件 IR"], parsed["规则集"]
    try:
        res = check(ir, rules)
        out_html = render(ir, rules, res)
    except ValueError as e:  # 缺键等数据问题：说明缺什么，而不是冒 traceback
        print(f"失败：{e}", file=sys.stderr)
        return 1
    Path(a.out).write_text(out_html, encoding="utf-8")
    print("已生成:", a.out)
    for w in res.get("warnings") or []:
        print("  提示:", w)
    print("  结构缺失:", [n for n, v, r in res["rows"] if v == "缺" and r] or "无")
    print("  引用体系:", res["citation"]["actual"], "→", res["citation"]["want"],
          "一致" if res["citation"]["ok"] else "需重排")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
