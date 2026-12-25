"""期刊规则集草稿的复核表单、手工修正、结构开关与发布校验。

从 tools/extract_journal.py 拆出，专注复核页（/journal/<id>/review）相关的
展示模型构建、事务性手工修正（apply_manual）与结构校验（validate）；
extract_journal.py 保留同名再导出，保证现有调用方与单测 100% 兼容。
"""

import math
import re
from copy import deepcopy
from datetime import date


def _ej():
    """延迟获取 extract_journal 模块，避免循环导入并兼容测试 monkeypatch。"""
    import extract_journal as ej
    return ej


# 复核页手工修正表单的分组。分组只影响展示顺序，字段本身仍以 FACTS 为准；
# 这里多出的 body_line / heading_levels 是成组项，由 apply_manual 特殊处理。
FIELD_GROUPS = (
    ("刊物标识", ("journal_name_zh", "journal_name_en", "journal_language",
                  "journal_issn", "journal_cn_number", "journal_sponsor")),
    ("页面", ("page_size", "margin_top_mm", "margin_bottom_mm",
              "margin_left_mm", "margin_right_mm", "columns")),
    ("正文", ("body_font_cn", "body_font_latin", "body_size_pt",
              "body_indent_chars", "body_align", "body_line")),
    ("题名与摘要", ("title_font_cn", "title_size_pt", "title_bold",
                    "subtitle_size_pt", "abstract_font_cn", "abstract_size_pt",
                    "title_en_size_pt", "title_en_bold", "footnote_size_pt")),
    ("标题体系", ("heading_numbering", "heading_max_level", "heading_level1_font",
                  "heading_level1_size", "heading_level1_bold",
                  "heading_level1_align", "heading_levels")),
    ("编号体例", ("numbering_tables", "numbering_figures", "numbering_equations")),
    ("引用", ("citation_system", "citation_style_id")),
    ("字数限制", ("limit_total", "limit_total_metric", "limit_abstract",
                  "limit_title_chars", "limit_keywords_min", "limit_keywords_max")),
    ("投稿形态", ("submission_anonymous", "author_page_required")),
    ("表图", ("table_caption_font", "table_caption_size",
              "figure_caption_font", "figure_caption_size")),
)

# 枚举值的中文展示。没有登记的枚举直接显示原值，不猜含义。
ENUM_LABELS = {
    "journal_language": {"zh": "中文", "en": "英文"},
    "page_size": {"A4": "A4", "B5": "B5", "16开": "16 开"},
    "body_align": {"both": "两端对齐", "left": "左对齐", "justify": "两端对齐（justify）"},
    "heading_level1_align": {"center": "居中", "left": "左对齐"},
    "heading_numbering": {"cn-hierarchical": "一、（一）1.",
                          "arabic": "1 / 1.1 / 1.1.1", "none": "不编号"},
    "citation_system": {"numbered": "顺序编码制（[1]）",
                        "author-year": "作者-年份制（（张三，2020））"},
    "limit_total_metric": {"A": "A：字符数（不计空格）",
                           "B": "B：中文字符数 + 英文单词数",
                           "C": "C：字符数（计空格）"},
}

# 结构要件（blocks[].required / statements / 匿名）的中文名。与 compliance_report
# 的展示口径保持一致；只用于复核页，不参与渲染。
STRUCT_BLOCK_LABELS = {
    "title": "标题", "subtitle": "副标题", "authors": "作者", "affiliations": "单位",
    "corresponding_author": "通讯作者", "abstract": "摘要", "keywords": "关键词",
    "classification_code": "分类号", "document_code": "文献标识码",
    "article_number": "文章编号", "body": "正文", "references": "参考文献",
    "appendix": "附录", "acknowledgement": "致谢", "highlights": "Highlights",
    "received_date": "收稿日期", "author_note": "作者简介", "endnotes": "文末尾注",
    "conflict_of_interest": "利益冲突声明", "data_availability": "数据可得性",
    "english_title": "英文标题", "english_abstract": "英文摘要",
    "english_keywords": "英文关键词", "english_authors": "英文作者",
    "english_affiliations": "英文单位",
}
STRUCT_STATEMENT_LABELS = {
    "copyright_transfer": "版权转让协议",
    "conflict_of_interest": "利益冲突声明",
    "data_availability": "数据可得性声明",
    "ai_declaration": "AI 使用声明",
    "originality": "原创性声明",
    "confidentiality": "保密审查",
}


def _field_options(key, kind):
    """枚举字段的可选项；布尔、文本、数值由模板按 kind 单独渲染。"""
    if kind.startswith("enum:"):
        labels = ENUM_LABELS.get(key) or {}
        return [{"value": v, "label": labels.get(v, v)}
                for v in kind[5:].split("|")]
    return []


def editable_fields(rules):
    """把当前规则集拆成复核页可编辑的分组字段。

    只暴露稿约最常规定、且渲染器真正消费的字段；blocks/statements 等
    结构字段仍按基线继承并在「沿用基线」清单里逐条披露，不在本表单里
    伪装成可安全手改。
    """
    ej = _ej()
    groups = []
    for title, keys in FIELD_GROUPS:
        fields = []
        for key in keys:
            if key == "body_line":
                ls = ej._get_path(rules, ("typography", "body", "line_spacing")) or {}
                mode = ls.get("mode") or "multiple"
                value = ls.get("value_pt") if mode == "exact" else ls.get("value")
                fields.append({"key": "body_line", "label": "行距",
                               "kind": "line", "mode": mode, "value": value})
                continue
            if key == "heading_levels":
                levels = ej._get_path(rules, ("headings", "levels")) or []
                fields.append({"key": "heading_levels", "label": "标题编号（每行一级）",
                               "kind": "levels",
                               "value": "\n".join(str(x) for x in levels)})
                continue
            path, kind, label = ej.FACTS[key]
            field = {"key": key, "label": label, "kind": kind,
                     "value": ej._get_path(rules, path)}
            options = _field_options(key, kind)
            if options:
                field["options"] = options
            fields.append(field)
        groups.append({"title": title, "fields": fields})
    return groups


def _equivalent_exact_pt(rules, value):
    """倍数行距折算出的固定磅值；字号缺失时按 10.5 兜底。"""
    size = ((rules.get("typography") or {}).get("body") or {}).get("size_pt") or 10.5
    return round(float(size) * float(value), 1)


def _apply_line_spacing(rules, mode, value):
    """把行距落到 rules.typography.body.line_spacing（exact / multiple）。"""
    spacing = {"mode": mode}
    if mode == "exact":
        spacing["value_pt"] = value
    else:
        spacing["value"] = value
        spacing["equivalent_exact_pt"] = _equivalent_exact_pt(rules, value)
    rules.setdefault("typography", {}).setdefault("body", {})["line_spacing"] = spacing


def _line_value(spacing, mode):
    """从 line_spacing 取当前值：固定值取 value_pt，倍数取 value。"""
    if mode == "exact":
        return spacing.get("value_pt")
    if mode == "multiple":
        return spacing.get("value")
    return None


def _is_english_block(block):
    """英文区块：显式 english_* 类型，或同一构件标了 lang: en。

    两种写法都在用：部分规则集把英文标题/摘要写成 title/abstract + lang:en，
    另一些用 english_title 这类类型名。英文区位置开关要两种都认。
    """
    if not isinstance(block, dict):
        return False
    return (str(block.get("type", "")).startswith("english_")
            or block.get("lang") == "en")


def _english_section_position(rules):
    """英文区（english_* / lang:en 块）当前在正文前还是正文后；没有返回空串。"""
    blocks = rules.get("blocks") or []
    idx = [i for i, b in enumerate(blocks) if _is_english_block(b)]
    if not idx:
        return ""
    body = next((i for i, b in enumerate(blocks)
                 if isinstance(b, dict) and b.get("type") == "body"), None)
    if body is None:
        return "front"
    return "back" if idx[0] > body else "front"


def _move_english_section(rules, where):
    """把 english_* 块整组移到正文前或正文后，组内顺序保持不变。

    只挪规则集里的区块顺序，不改任何字段值。英文区放首页还是文末是
    刊物结构差异（经济研究放文末、统计研究放首页），此前只能手改
    draft.json；复核页给出开关后仍走同一条 apply_manual 事务。
    """
    blocks = rules.get("blocks") or []
    group = [b for b in blocks if _is_english_block(b)]
    if not group:
        return False
    rest = [b for b in blocks if id(b) not in {id(x) for x in group}]
    if where == "back":
        at = next((i for i, b in enumerate(rest)
                   if isinstance(b, dict) and b.get("type") == "appendix"), len(rest))
        new = rest[:at] + group + rest[at:]
    else:
        at = next((i for i, b in enumerate(rest)
                   if isinstance(b, dict) and b.get("type") == "body"), None)
        if at is None:
            at = next((i + 1 for i, b in enumerate(rest)
                       if isinstance(b, dict)
                       and b.get("type") in ("keywords", "classification_code")),
                      len(rest))
        new = rest[:at] + group + rest[at:]
    if new == blocks:
        return False
    rules["blocks"] = new
    return True


def structural_fields(rules):
    """复核页的结构开关：匿名、作者页、区块必备/可选、声明必备/可选。

    这些字段原先只按基线继承、在「沿用基线」清单里逐条披露，用户想改只能
    手改 draft.json。目标刊结构与基线不同很常见（要不要英文摘要、要不要
    作者信息页、声明是不是必备），这里做成可视开关；保存仍走同一条
    apply_manual 事务，改动计入「手工修正」并从继承披露里移出。
    """
    sub = rules.get("submission") or {}
    blocks = []
    for i, b in enumerate(rules.get("blocks") or []):
        if not isinstance(b, dict) or not b.get("type"):
            continue
        lang = b.get("lang")
        label = STRUCT_BLOCK_LABELS.get(b["type"], b.get("type"))
        blocks.append({
            "index": i, "type": b["type"], "lang": lang or "",
            "label": label + (f"（{lang}）" if lang else ""),
            "required": bool(b.get("required")),
        })
    statements = []
    for key, conf in (rules.get("statements") or {}).items():
        conf = conf if isinstance(conf, dict) else {}
        statements.append({
            "key": key, "label": STRUCT_STATEMENT_LABELS.get(key, key),
            "required": bool(conf.get("required")),
        })
    ap = (sub.get("author_page") or {}).get("separate_page")
    return {
        "anonymous": bool(sub.get("anonymous")),
        "author_page": bool(ap),
        # 英文区位置：front（正文前）/ back（正文后）/ ""（该刊没有英文块）
        "english_section": _english_section_position(rules),
        "blocks": blocks,
        "statements": statements,
    }


def _apply_structural(rules, structural, manual):
    """把结构开关并入草稿；与 apply_manual 同一事务，出错前不落盘。

    structural 是「开关名 → 期望值」的完整映射（未提交的复选框由调用方
    填 False）。只处理与当前值不同的项，避免一次保存把所有结构字段都记成
    「手工修正」、清零继承披露。
    """
    ej = _ej()

    def record(key, label, value, previous, path):
        manual[key] = {"label": label, "value": value,
                       "previous": ej._displayable(previous), "path": list(path)}

    sub = rules.setdefault("submission", {})
    if "anonymous" in structural:
        old = bool(sub.get("anonymous"))
        new = bool(structural["anonymous"])
        if old != new:
            sub["anonymous"] = new
            record("structural:anonymous", "正文匿名（双盲）", new, old,
                   ("submission", "anonymous"))
    if "author_page" in structural:
        ap = sub.setdefault("author_page", {})
        old = bool(ap.get("separate_page"))
        new = bool(structural["author_page"])
        if old != new:
            ap["separate_page"] = new
            record("structural:author_page", "作者信息单独成页", new, old,
                   ("submission", "author_page", "separate_page"))
    if structural.get("english_section") in ("front", "back"):
        old = _english_section_position(rules)
        if old and old != structural["english_section"]:
            _move_english_section(rules, structural["english_section"])
            record("structural:english_section", "英文区位置",
                   structural["english_section"], old, ("blocks",))
    for i, want in (structural.get("blocks") or {}).items():
        blocks = rules.get("blocks") or []
        if not (0 <= int(i) < len(blocks)) or not isinstance(blocks[int(i)], dict):
            continue
        b = blocks[int(i)]
        old = bool(b.get("required"))
        new = bool(want)
        if old == new:
            continue
        b["required"] = new
        label = STRUCT_BLOCK_LABELS.get(b.get("type"), b.get("type")) + "·必备"
        record(f"structural:blocks:{i}", label, new, old, ("blocks", int(i), "required"))
    for key, want in (structural.get("statements") or {}).items():
        st = rules.setdefault("statements", {})
        conf = st.get(key)
        if not isinstance(conf, dict):
            continue
        old = bool(conf.get("required"))
        new = bool(want)
        if old == new:
            continue
        conf["required"] = new
        label = STRUCT_STATEMENT_LABELS.get(key, key) + "·必备"
        record(f"structural:statements:{key}", label, new, old,
               ("statements", key, "required"))


def apply_manual(rules, values, structural=None):
    """把复核页提交的字段修正并入草稿。返回 (rules, report, errors)。

    表单每次提交全部字段，所以这里只处理**与当前值不同**的字段：若把所有
    字段都记成「手工修正」，「沿用基线」披露会瞬间清零，也就失去了复核页
    存在的意义。

    有错误时返回原 rules 与错误清单，调用方不得落盘半份修改。
    """
    ej = _ej()
    out = deepcopy(rules)
    verification = out.setdefault("verification", {})
    ext = verification.setdefault("extraction", {})
    # 手工修正后的继承披露必须对回这份草稿自己的基线；固定用默认基线会
    # 让选过英文/其他基线的草稿把「与基线相同」判错。
    base, base_id = ej.baseline_rules(ext.get("baseline") or None)
    raw_used = ext.get("used")
    used = dict(raw_used) if isinstance(raw_used, dict) else {}
    raw_manual = ext.get("manual")
    manual = dict(raw_manual) if isinstance(raw_manual, dict) else {}
    unverified = list(ext.get("unverified") or [])
    errors = []
    body_size_changed = False

    def take_evidence(key):
        item = used.pop(key, None)
        return item.get("evidence", "") if isinstance(item, dict) else ""

    def drop_unverified(key):
        return [u for u in unverified
                if not (isinstance(u, dict) and u.get("key") == key)]

    for key, (path, kind, label) in ej.FACTS.items():
        raw = values.get(key)
        if raw is None:
            continue
        if isinstance(raw, str) and not raw.strip():
            continue                  # 留空 = 不改，不拿空串清掉当前值
        val, why = ej._cast(raw, kind)
        if val is None:
            errors.append(f"{label}：{why}")
            continue
        old = ej._get_path(out, path)
        if old == val:
            continue                  # 未改动，不记「手工修正」
        if not ej._set_path(out, path, val):
            errors.append(f"{label}：字段路径不可写")
            continue
        evidence = take_evidence(key)
        unverified = drop_unverified(key)
        entry = {"label": label, "value": val, "previous": ej._displayable(old)}
        if evidence:
            entry["evidence"] = evidence
        manual[key] = entry
        if key == "body_size_pt":
            body_size_changed = True

    if "heading_levels" in values:
        raw = values.get("heading_levels")
        levels = []
        if isinstance(raw, str):
            for line in raw.replace("|", "\n").splitlines():
                part = line.strip()
                if part:
                    levels.append(part)
        if not levels:
            errors.append("标题编号：至少保留一级（每行一级，如 一、/（一）/1.）")
        elif len(levels) > 8:
            errors.append("标题编号：最多 8 级")
        elif any(len(x) > 20 for x in levels):
            errors.append("标题编号：单级编号不超过 20 个字符")
        else:
            current = ej._get_path(out, ("headings", "levels")) or []
            if levels != current:
                evidence = take_evidence("heading_levels")
                unverified = drop_unverified("heading_levels")
                out.setdefault("headings", {})["levels"] = levels
                out["headings"]["max_level"] = min(len(levels), 4)
                entry = {"label": "标题编号", "value": levels,
                         "previous": ej._displayable(current)}
                if evidence:
                    entry["evidence"] = evidence
                manual["heading_levels"] = entry

    if "body_line_mode" in values or "body_line_value" in values:
        mode = str(values.get("body_line_mode") or "").strip()
        if mode:
            if mode not in ("exact", "multiple"):
                errors.append("行距：模式只能是固定值或倍数")
            else:
                spacing = ej._get_path(out, ("typography", "body", "line_spacing")) or {}
                raw_value = str(values.get("body_line_value") or "").strip()
                if not raw_value:
                    current_value = _line_value(spacing, mode)
                    raw_value = "" if current_value is None else str(current_value)
                try:
                    value = float(raw_value)
                except (TypeError, ValueError):
                    value = None
                if value is None or not math.isfinite(value):
                    errors.append("行距：数值无效")
                elif value <= 0:
                    errors.append("行距：必须大于 0")
                else:
                    old_mode = spacing.get("mode")
                    old_value = _line_value(spacing, old_mode) if old_mode else None
                    if old_mode != mode or old_value != value:
                        evidence = take_evidence("body_line")
                        unverified = drop_unverified("body_line")
                        _apply_line_spacing(out, mode, value)
                        entry = {"label": "行距", "value": f"{mode} {value:g}",
                                 "previous": ej._displayable(spacing)}
                        if evidence:
                            entry["evidence"] = evidence
                        manual["body_line"] = entry

    # 字号改了、行距是倍数制：折算磅值要跟着变，否则规格页与审计的依据
    # 还是旧字号算出来的数。
    if body_size_changed:
        body = (out.get("typography") or {}).get("body") or {}
        spacing = body.get("line_spacing") or {}
        if spacing.get("mode") == "multiple" and spacing.get("value"):
            spacing["equivalent_exact_pt"] = _equivalent_exact_pt(out, spacing["value"])

    # 结构开关（匿名/作者页/区块必备/声明必备）与字段修正同一事务：
    # 有错时整单不落盘，草稿不会出现「字段改了、结构没改」的半份状态。
    if structural is not None:
        _apply_structural(out, structural, manual)

    if errors:
        return rules, None, errors

    written = ej.written_paths(used,
                               name_zh=(out.get("journal") or {}).get("name_zh") or "")
    written |= ej.manual_paths(manual)
    inherited = ej.collect_inherited(base, out, written)

    ext["used"] = used
    ext["manual"] = manual
    ext["unverified"] = unverified
    ext["inherited"] = inherited
    ext["edited_at"] = date.today().isoformat()
    ext.setdefault("mode", "manual" if not used else "ai")

    if manual and used:
        verified_by = "AI 抽取 + 人工修正，未经人工核对"
    elif manual:
        verified_by = "手工建库，未经稿约抽取"
    elif used:
        verified_by = "AI 从稿约抽取，未经人工核对"
    else:
        verified_by = "基线草稿，未经稿约核对"
    verification["verified_by"] = verified_by

    source = ext.get("source_file") or "未知来源"
    dropped = ext.get("dropped") or []
    verification["notes"] = (
        f"来源 {source}；{len(used)} 项有原文依据，{len(manual)} 项手工修正，"
        f"{len(inherited)} 项沿用基线值，{len(dropped)} 项被丢弃，"
        f"{len(unverified)} 项未证实未采用")
    out["assumptions"] = ej.derive_assumptions(inherited, base_id)

    report = validate(out, inherited=inherited, dropped=dropped)
    report["stats"] = {"extracted": len(used), "inherited": len(inherited),
                       "manual": len(manual), "dropped": len(dropped),
                       "unverified": len(unverified)}
    return out, report, []


def validate(rules, *, inherited=None, dropped=None):
    """结构性校验。errors 不阻断保存，但阻断发布。"""
    errs, warns = [], []

    # blocks 是列表，其余是字典——混在一个循环里判会误报
    for k in ("journal", "page", "typography", "headings", "citation",
              "submission", "tables", "figures"):
        if not isinstance(rules.get(k), dict):
            errs.append({"field": k, "msg": f"缺少 {k} 区块"})
    if not isinstance(rules.get("blocks"), list):
        errs.append({"field": "blocks", "msg": "缺少 blocks 区块"})

    if not (rules.get("journal") or {}).get("name_zh"):
        errs.append({"field": "journal.name_zh", "msg": "缺中文刊名"})
    if not re.match(r"^[a-z0-9_]{2,24}$", str((rules.get("journal") or {}).get("id") or "")):
        errs.append({"field": "journal.id", "msg": "期刊代号只能用小写字母、数字、下划线"})
    if not (rules.get("blocks") or []):
        errs.append({"field": "blocks", "msg": "必备区块清单为空"})

    body = (rules.get("typography") or {}).get("body") or {}
    size = body.get("size_pt")
    if not isinstance(size, (int, float)) or not (5 <= size <= 72):
        errs.append({"field": "typography.body.size_pt", "msg": f"正文字号异常：{size}"})
    ls = body.get("line_spacing") or {}
    if ls.get("mode") == "exact" and not ls.get("value_pt"):
        errs.append({"field": "typography.body.line_spacing", "msg": "固定行距缺磅值"})
    if ls.get("mode") == "multiple" and not ls.get("value"):
        errs.append({"field": "typography.body.line_spacing", "msg": "倍数行距缺倍数"})

    mm = (rules.get("page") or {}).get("margin_mm") or {}
    for side in ("top", "bottom", "left", "right"):
        v = mm.get(side)
        if not isinstance(v, (int, float)) or not (5 <= v <= 80):
            warns.append({"field": f"page.margin_mm.{side}", "msg": f"{side} 边距异常：{v}"})

    lv = (rules.get("headings") or {}).get("levels") or []
    if not lv:
        errs.append({"field": "headings.levels", "msg": "标题编号体系为空"})

    kw = (rules.get("limits") or {}).get("keywords") or {}
    if kw.get("min") and kw.get("max") and kw["min"] > kw["max"]:
        warns.append({"field": "limits.keywords", "msg": "关键词下限大于上限"})

    for d in (dropped or []):
        warns.append({"field": d["label"], "msg": f"已丢弃：{d['why']}"})

    return {"errors": errs, "warnings": warns,
            "ok_to_publish": not errs,
            "needs_review": len(inherited or [])}
