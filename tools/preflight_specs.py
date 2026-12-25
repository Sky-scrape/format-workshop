"""版式体检期望规格构造器：将目标期刊规则集展开为各块类型的显式格式期望。

从 tools/preflight.py 拆出，集中维护正文、标题、主副标题、作者、语义块、
摘要、作者简介、参考文献、题注、表注、图片等 11 类块的期望规格构造，
与 render_from_ir.py 保持同一取值口径。
"""

from __future__ import annotations

from fields_registry import SEMANTIC
from render_from_ir import DEFAULTS, block_text
from render_preflight import FIX_AUTO, FIX_MANUAL
from rules_ref import resolvable


# ---------------------------------------------------------------- 基础读值

def _ref(rules, *cands):
    """挑一个能被 rules_ref 解析的规则引用。

    体检条目的 rule 必须真的能落到规则集里的一个值上（DESIGN §6/§8.5 的
    同一条要求）。候选路径可能因刊而异（有的刊没有 typography.references），
    逐个试，全落空时退回 journal 根——报告里有个能点开的引用，好过坏引用。
    """
    for ref in cands:
        if ref and resolvable(rules, ref):
            return ref
    return "journal"


def _body_line(rules):
    """正文行距目标：与 render_from_ir.main 的开头逐字同口径。

    返回 (倍数, 固定磅值)。倍数为真时固定磅值为 None；固定值缺省时落
    DEFAULTS["body_line_pt"]（代码约定，报告里要标缺省）。
    """
    body = (rules.get("typography") or {}).get("body") or {}
    ls = body.get("line_spacing") or {}
    mult = ls.get("value") if ls.get("mode") == "multiple" else None
    pt = (
        None
        if mult
        else (
            ls.get("value_pt")
            or ls.get("equivalent_exact_pt")
            or DEFAULTS["body_line_pt"][0]
        )
    )
    return mult, pt


def _line_ref(rules, owner, mult, pt, own):
    """行距条目的规则引用；own=False 表示落到了正文行距/代码缺省上。"""
    if mult:
        return _ref(rules, f"{owner}.line_spacing.value", owner)
    if own:
        return _ref(
            rules,
            f"{owner}.line_spacing.value_pt",
            f"{owner}.line_spacing.equivalent_exact_pt",
            owner,
        )
    body = "typography.body"
    body_ls = (rules.get("typography") or {}).get("body", {}).get("line_spacing") or {}
    if body_ls.get("mode") == "multiple":
        return _ref(rules, f"{body}.line_spacing.value", body)
    if body_ls.get("value_pt"):
        return _ref(rules, f"{body}.line_spacing.value_pt", body)
    if body_ls.get("equivalent_exact_pt"):
        return _ref(rules, f"{body}.line_spacing.equivalent_exact_pt", body)
    return _ref(rules, f"{body}.line_spacing.value_pt~", body)


def _line_def_note(rules):
    """正文行距落到代码缺省时的说明；有明文/实测值时返回空串。"""
    body_ls = (rules.get("typography") or {}).get("body", {}).get("line_spacing") or {}
    if body_ls.get("mode") == "multiple":
        return ""
    if body_ls.get("value_pt") or body_ls.get("equivalent_exact_pt"):
        return ""
    return f"本刊未声明固定行距，取代码缺省值 {DEFAULTS['body_line_pt'][0]:g}pt"


# ---------------------------------------------------------------- 期望规格

def _latin_spec(rules, body):
    """正文西文字体规格：值 / rule 引用 / 未声明说明，各 spec 共用同一口径。"""
    latin = body.get("font_latin")
    return (
        latin or "Times New Roman",
        _ref(rules, "typography.body.font_latin~", "typography.body"),
        "" if latin else "（本刊未声明西文字体，按 Times New Roman）",
    )


def _body_spec(rules):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    cn = body.get("font_cn")
    size = body.get("size_pt")
    mult, pt = _body_line(rules)
    line = {"mult": mult} if mult else {"pt": pt}
    indent = body.get("first_line_indent_chars", 2)
    spec = {}
    if cn:
        spec["cn"] = (cn, _ref(rules, "typography.body.font_cn", "typography.body"), "")
    spec["latin"] = _latin_spec(rules, body)
    if size:
        spec["size"] = (
            size,
            _ref(rules, "typography.body.size_pt", "typography.body"),
            "",
        )
    spec["align"] = (
        "both",
        _ref(rules, "typography.body.align~", "typography.body"),
        "",
        FIX_AUTO,
    )
    body_ls = body.get("line_spacing") or {}
    own_line = bool(
        mult or body_ls.get("value_pt") or body_ls.get("equivalent_exact_pt")
    )
    spec["line"] = (
        line,
        _line_ref(rules, "typography.body", mult, pt, own_line),
        "（" + _line_def_note(rules) + "）" if _line_def_note(rules) else "",
        FIX_AUTO,
    )
    if isinstance(indent, (int, float)):
        spec["indent"] = (
            ("first_line", float(indent)),
            _ref(rules, "typography.body.first_line_indent_chars", "typography.body"),
            "",
            FIX_AUTO,
        )
    return spec


def _heading_spec(rules, level):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    hd = rules.get("headings") or {}
    lv = hd.get("level1") if level == 1 else (hd.get(f"level{level}") or {})
    lv = lv or {}
    inline = level >= 4 and bool(lv.get("inline_with_body"))
    cn = lv.get("font_cn") or body.get("font_cn")
    size = lv.get("size_pt") or body.get("size_pt")
    align = lv.get("align") or ("center" if level == 1 else "left")
    if inline:
        # 行内四级标题按正文套版：字体字号行距缩进都取正文，只有编号前缀
        # 按 level4 模板重写。spec 必须与渲染器同一口径，否则幂等闸会假红。
        cn = body.get("font_cn")
        size = body.get("size_pt")
    mult, pt = _body_line(rules)
    if mult:
        line = {"mult": mult}
        line_ref = _line_ref(rules, "typography.body", mult, pt, False)
    elif not inline and lv.get("line_multiple") and size:
        line = {"pt": max(pt or 0, round(size * lv["line_multiple"]))}
        line_ref = _ref(
            rules, f"headings.level{level}.line_multiple", f"headings.level{level}"
        )
    else:
        line = {"pt": pt}
        line_ref = _line_ref(rules, "typography.body", mult, pt, False)

    spec = {}
    cn_ref = (
        _ref(rules, "typography.body.font_cn", "typography.body")
        if inline
        else _ref(
            rules,
            f"headings.level{level}.font_cn",
            "headings.level1" if level == 1 else f"headings.level{level}~",
            "typography.body.font_cn",
        )
    )
    if cn:
        spec["cn"] = (cn, cn_ref, "")
    size_ref = (
        _ref(rules, "typography.body.size_pt", "typography.body")
        if inline
        else _ref(
            rules,
            f"headings.level{level}.size_pt",
            "headings.level1" if level == 1 else f"headings.level{level}~",
            "typography.body.size_pt",
        )
    )
    if size:
        spec["size"] = (size, size_ref, "")
    spec["align"] = (
        align,
        _ref(
            rules,
            f"headings.level{level}.align",
            "headings.level1" if level == 1 else f"headings.level{level}~",
            "headings.level1",
        ),
        "",
        FIX_AUTO,
    )
    spec["line"] = (line, line_ref, "", FIX_AUTO)
    bold = False if inline else lv.get("bold", False)
    if bold is not None:
        spec["bold"] = (
            bool(bold),
            _ref(rules, "typography.body", "typography.body")
            if inline
            else _ref(
                rules,
                f"headings.level{level}.bold",
                "headings.level1" if level == 1 else f"headings.level{level}~",
            ),
            "",
            FIX_AUTO,
        )
    # 一级标题不缩进；二至四级按 indent_chars，未声明/为 0 时渲染器会清掉缩进。
    # 行内四级跟正文首行缩进，不是标题自己的 indent_chars。
    if level == 1:
        spec["indent"] = (("none", 0.0), _ref(rules, "headings.level1"), "", FIX_AUTO)
    elif inline:
        chars = body.get("first_line_indent_chars", 2)
        spec["indent"] = (
            (("first_line", float(chars)) if chars else ("none", 0.0)),
            _ref(rules, "typography.body.first_line_indent_chars", "typography.body"),
            "",
            FIX_AUTO,
        )
    else:
        chars = lv.get("indent_chars")
        spec["indent"] = (
            (("first_line", float(chars)) if chars else ("none", 0.0)),
            _ref(
                rules,
                f"headings.level{level}.indent_chars",
                f"headings.level{level}~",
                "typography.body.first_line_indent_chars",
            ),
            "",
            FIX_AUTO,
        )
    return spec


def _title_spec(rules, which):
    """主标题/副标题。渲染器固定居中、不加粗；规则集若声明了别的值，
    偏差只能记 manual——那是渲染器的已知缺口，不能许诺自动修正。"""
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    tp = typo.get(which)
    fallback = []
    if tp is None:
        tp = {}
        fallback = [f"{which}_font_cn", f"{which}_size_pt"]
    size = (
        tp["size_pt"]
        if "size_pt" in tp
        else (
            DEFAULTS[f"{which}_size_pt"][0]
            if which == "subtitle"
            else DEFAULTS["title_size_pt"][0]
        )
    )
    cn = (
        tp["font_cn"]
        if "font_cn" in tp
        else (
            DEFAULTS[f"{which}_font_cn"][0]
            if which == "subtitle"
            else DEFAULTS["title_font_cn"][0]
        )
    )
    decl_align = tp.get("align")
    decl_bold = tp.get("bold")
    spec = {}
    if cn:
        spec["cn"] = (
            cn,
            _ref(
                rules,
                f"typography.{which}.font_cn",
                f"typography.{which}~",
                "typography.body.font_cn",
            ),
            "（本刊未声明，取代码缺省值）" if "font_cn" in fallback else "",
        )
    if size:
        spec["size"] = (
            size,
            _ref(
                rules,
                f"typography.{which}.size_pt",
                f"typography.{which}~",
                "typography.body.size_pt",
            ),
            "（本刊未声明，取代码缺省值）" if "size_pt" in fallback else "",
        )
    spec["latin"] = _latin_spec(rules, body)
    if decl_align and decl_align != "center":
        spec["align"] = (
            decl_align,
            _ref(rules, f"typography.{which}.align", f"typography.{which}"),
            "；渲染器目前固定居中，排版后需手工核对",
            FIX_MANUAL,
        )
    else:
        spec["align"] = ("center", _ref(rules, f"typography.{which}"), "", FIX_AUTO)
    if size:
        line_pt = round(size * DEFAULTS[f"{which}_line_mult"][0])
        spec["line"] = (
            {"pt": line_pt},
            _ref(rules, f"typography.{which}"),
            "（行距按字号×1.5 折算，代码约定）",
            FIX_AUTO,
        )
    if decl_bold is True:
        spec["bold"] = (
            True,
            _ref(rules, f"typography.{which}.bold", f"typography.{which}"),
            "；渲染器目前固定不加粗，排版后需手工核对",
            FIX_MANUAL,
        )
    else:
        spec["bold"] = (False, _ref(rules, f"typography.{which}"), "", FIX_AUTO)
    spec["indent"] = (("none", 0.0), _ref(rules, f"typography.{which}"), "", FIX_AUTO)
    # 主标题字间距：渲染器在 front_matter 的首段读 letter_spacing_pt（副标题
    # 不读，所以只给 title 建检查项）。0 也是真目标——set_run 会清除已有字间距。
    if which == "title" and tp.get("letter_spacing_pt") is not None:
        pts = tp["letter_spacing_pt"]
        target = round(float(pts) * 20) if pts else None
        spec["spacing"] = (
            target,
            _ref(rules, "typography.title.letter_spacing_pt", "typography.title"),
            "",
            FIX_AUTO,
        )
    return spec


def _authors_spec(rules):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    au = typo.get("authors") or {}
    cn = au.get("font_cn", body.get("font_cn"))
    size = au.get("size_pt") or body.get("size_pt")
    _mult, pt = _body_line(rules)
    spec = {}
    if cn:
        spec["cn"] = (
            cn,
            _ref(rules, "typography.authors.font_cn", "typography.body.font_cn"),
            "",
        )
    if size:
        spec["size"] = (
            size,
            _ref(rules, "typography.authors.size_pt", "typography.body.size_pt"),
            "",
        )
    spec["latin"] = _latin_spec(rules, body)
    if "align" in au and au.get("align"):
        spec["align"] = (
            au["align"],
            _ref(rules, "typography.authors.align", "typography.authors~"),
            "",
            FIX_AUTO,
        )
    elif "align" not in au:
        spec["align"] = (
            "center",
            _ref(rules, "typography.authors~", "typography.body"),
            "",
            FIX_AUTO,
        )
    # 渲染器作者行按 1.5 倍字号折算固定行距（代码约定）
    spec["line"] = (
        {"pt": max(pt or 0, round(size * DEFAULTS["authors_line_mult"][0]))},
        _ref(rules, "typography.authors~", "typography.body"),
        "（行距按字号×1.5 折算，代码约定）",
        FIX_AUTO,
    )
    spec["bold"] = (
        False,
        _ref(rules, "typography.authors~", "typography.body"),
        "",
        FIX_AUTO,
    )
    spec["indent"] = (
        ("none", 0.0),
        _ref(rules, "typography.authors~", "typography.body"),
        "",
        FIX_AUTO,
    )
    return spec


def _semantic_spec(rules, btype):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    key, align, bold = SEMANTIC[btype]
    tp = typo.get(key) or body
    # 分类号行（中文三码 / 英文 JEL）若单列了 typography.classification，
    # 渲染器与体检都按它核，不能一处读 abstract、一处读 classification。
    if btype == "classification" and typo.get("classification"):
        tp = typo["classification"]
        align = tp.get("align", align)
    size = tp.get("size_pt", body.get("size_pt"))
    latin = body.get("font_latin") or "Times New Roman"
    if btype == "english_title":
        ten = typo.get("title_en")
        if ten:
            tp = ten
            size = ten.get("size_pt", size)
            align = ten.get("align", align)
            bold = ten.get("bold", bold)
            latin = ten.get("font_latin", latin)
        else:
            # 没单列英文标题样式的刊：渲染器取「标题与副标题中较小的字号」，
            # 免得英文标题压过中文标题（render_from_ir 的 english_title 分支）
            sub = typo.get("subtitle") or {}
            sub_sz = sub.get("size_pt", size)
            if isinstance(sub_sz, (int, float)) and isinstance(size, (int, float)):
                size = min(size, sub_sz)
    mult, pt = _body_line(rules)
    line = {"mult": mult} if mult else {"pt": pt}
    rule = (
        "typography.title_en"
        if (btype == "english_title" and typo.get("title_en"))
        else "typography.classification"
        if (btype == "classification" and typo.get("classification"))
        else f"typography.{key}"
        if typo.get(key)
        else "typography.body"
    )
    cn = tp.get("font_cn", body.get("font_cn"))
    spec = {}
    if cn:
        spec["cn"] = (cn, _ref(rules, f"{rule}.font_cn", rule), "")
    if size:
        spec["size"] = (size, _ref(rules, f"{rule}.size_pt", rule), "")
    spec["latin"] = (
        latin,
        _ref(rules, f"{rule}.font_latin~", "typography.body.font_latin~", "typography.body"),
        "",
    )
    spec["align"] = (align, _ref(rules, f"{rule}.align~", rule), "", FIX_AUTO)
    spec["line"] = (
        line,
        _line_ref(rules, "typography.body", mult, pt, False),
        "",
        FIX_AUTO,
    )
    spec["bold"] = (bool(bold), _ref(rules, f"{rule}.bold~", rule), "", FIX_AUTO)
    spec["indent"] = (("none", 0.0), _ref(rules, rule), "", FIX_AUTO)
    return spec


def _abstract_spec(rules, btype):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    key = btype
    absp = typo.get(key) or typo.get("abstract") or {}
    cn = absp.get("font_cn", body.get("font_cn"))
    size = absp.get("size_pt", body.get("size_pt"))
    mult, pt = _body_line(rules)
    own_ls = absp.get("line_spacing") or {}
    own_pt = own_ls.get("value_pt") or own_ls.get("equivalent_exact_pt")
    if mult:
        line = {"mult": mult}
        line_ref = _line_ref(rules, "typography.body", mult, pt, False)
    elif own_pt:
        line = {"pt": own_pt}
        line_ref = _ref(
            rules,
            f"typography.{key}.line_spacing.value_pt",
            f"typography.{key}.line_spacing.equivalent_exact_pt",
            f"typography.{key}",
        )
    else:
        line = {"pt": pt}
        line_ref = _line_ref(rules, "typography.body", mult, pt, False)
    base_rule = (
        f"typography.{key}"
        if typo.get(key)
        else "typography.abstract"
        if typo.get("abstract")
        else "typography.body"
    )
    spec = {}
    if cn:
        spec["cn"] = (cn, _ref(rules, f"{base_rule}.font_cn", base_rule), "")
    if size:
        spec["size"] = (size, _ref(rules, f"{base_rule}.size_pt", base_rule), "")
    spec["latin"] = _latin_spec(rules, body)
    spec["align"] = ("both", _ref(rules, base_rule), "", FIX_AUTO)
    spec["line"] = (line, line_ref, "", FIX_AUTO)
    indent = body.get("first_line_indent_chars", 2)
    if isinstance(indent, (int, float)):
        spec["indent"] = (
            ("first_line", float(indent)),
            _ref(rules, "typography.body.first_line_indent_chars", "typography.body"),
            "",
            FIX_AUTO,
        )
    return spec


def _author_note_spec(rules, p, label):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    an = typo.get("author_note") or {}
    size = an.get("size_pt") or body.get("size_pt")
    is_label = block_text(p).strip() == label
    own_ls = an.get("line_spacing") or {}
    own_pt = own_ls.get("value_pt") or own_ls.get("equivalent_exact_pt")
    line_pt = own_pt or round((size or 0) * DEFAULTS["author_note_line_mult"][0], 1)
    rule = _ref(rules, "typography.author_note", "typography.body")
    spec = {}
    if is_label:
        cn = an.get("label_font_cn", DEFAULTS["author_note_label_font_cn"][0])
        if cn:
            spec["cn"] = (
                cn,
                _ref(
                    rules,
                    "typography.author_note.label_font_cn~",
                    "typography.author_note~",
                    "typography.body.font_cn",
                ),
                "（本刊未声明，取代码缺省值）" if "label_font_cn" not in an else "",
            )
        align = an.get("heading_align", "left") if "heading_align" in an else "left"
        if align:
            spec["align"] = (
                align,
                _ref(rules, "typography.author_note.heading_align~", rule),
                "",
                FIX_AUTO,
            )
        indent_chars = an.get("heading_indent_chars") or body.get(
            "first_line_indent_chars", 2
        )
    else:
        cn = an.get("font_cn", body.get("font_cn"))
        spec["cn"] = (
            cn,
            _ref(rules, "typography.author_note.font_cn~", rule, "typography.body"),
            "",
        )
        spec["align"] = ("both", rule, "", FIX_AUTO)
        indent_chars = body.get("first_line_indent_chars", 2)
    if size:
        spec["size"] = (size, _ref(rules, "typography.author_note.size_pt~", rule), "")
    spec["latin"] = _latin_spec(rules, body)
    if line_pt:
        spec["line"] = (
            {"pt": line_pt},
            _ref(rules, "typography.author_note.line_spacing.value_pt~", rule),
            "" if own_pt else "（行距按字号×1.6 折算，代码约定）",
            FIX_AUTO,
        )
    if isinstance(indent_chars, (int, float)) and indent_chars:
        spec["indent"] = (
            ("first_line", float(indent_chars)),
            _ref(
                rules,
                "typography.author_note.heading_indent_chars~",
                "typography.body.first_line_indent_chars",
            ),
            "",
            FIX_AUTO,
        )
    else:
        spec["indent"] = (("none", 0.0), rule, "", FIX_AUTO)
    return spec


def _reference_spec(rules):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    ref_tp = typo.get("references") or {}
    rl = (rules.get("citation") or {}).get("reference_list") or {}
    cn = ref_tp.get("font_cn", body.get("font_cn"))
    size = ref_tp.get("size_pt", body.get("size_pt"))
    mult, pt = _body_line(rules)
    own_ls = ref_tp.get("line_spacing") or {}
    own_pt = own_ls.get("value_pt") or own_ls.get("equivalent_exact_pt")
    if ref_tp.get("line_single"):
        line = {"mult": 1.0}
        line_ref = _ref(
            rules, "typography.references.line_single", "typography.references"
        )
    elif mult:
        line = {"mult": mult}
        line_ref = _line_ref(rules, "typography.body", mult, pt, False)
    elif own_pt:
        line = {"pt": own_pt}
        line_ref = _ref(
            rules,
            "typography.references.line_spacing.value_pt",
            "typography.references.line_spacing.equivalent_exact_pt",
            "typography.references",
        )
    else:
        line = {"pt": pt}
        line_ref = _line_ref(rules, "typography.body", mult, pt, False)
    spec = {}
    if cn:
        spec["cn"] = (
            cn,
            _ref(rules, "typography.references.font_cn", "typography.body.font_cn"),
            "",
        )
    if size:
        spec["size"] = (
            size,
            _ref(rules, "typography.references.size_pt", "typography.body.size_pt"),
            "",
        )
    spec["latin"] = _latin_spec(rules, body)
    spec["align"] = (
        "both",
        _ref(rules, "typography.references", "typography.body"),
        "",
        FIX_AUTO,
    )
    spec["line"] = (line, line_ref, "", FIX_AUTO)
    spec["bold"] = (
        False,
        _ref(rules, "typography.references", "typography.body"),
        "",
        FIX_AUTO,
    )
    hang = rl.get("hanging_indent_chars")
    indent_chars = rl.get("indent_chars")
    if hang:
        spec["indent"] = (
            ("hanging", float(hang)),
            _ref(
                rules,
                "citation.reference_list.hanging_indent_chars",
                "citation.reference_list",
            ),
            "",
            FIX_AUTO,
        )
    elif indent_chars:
        spec["indent"] = (
            ("first_line", float(indent_chars)),
            _ref(
                rules,
                "citation.reference_list.indent_chars",
                "citation.reference_list",
            ),
            "",
            FIX_AUTO,
        )
    else:
        spec["indent"] = (
            ("none", 0.0),
            _ref(rules, "citation.reference_list", "citation"),
            "（本刊未要求条目缩进，排版时会清除）",
            FIX_AUTO,
        )
    return spec


def _caption_spec(rules):
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    tables = rules.get("tables") or {}
    size = (
        tables["caption_size_pt"] if "caption_size_pt" in tables else body.get("size_pt")
    )
    font = (
        tables["caption_font_cn"]
        if "caption_font_cn" in tables
        else DEFAULTS["caption_font_cn"][0]
    )
    mult, pt = _body_line(rules)
    line = {"mult": mult} if mult else {"pt": pt}
    spec = {}
    if font:
        spec["cn"] = (
            font,
            _ref(rules, "tables.caption_font_cn~", "tables.caption_size_pt~", "tables"),
            "（本刊未声明题注字体，取代码缺省值）"
            if "caption_font_cn" not in tables
            else "",
        )
    if size:
        spec["size"] = (size, _ref(rules, "tables.caption_size_pt~", "tables"), "")
    spec["latin"] = _latin_spec(rules, body)
    spec["align"] = ("center", _ref(rules, "tables.caption_align~", "tables"), "", FIX_AUTO)
    spec["line"] = (
        line,
        _line_ref(rules, "typography.body", mult, pt, False),
        "",
        FIX_AUTO,
    )
    spec["bold"] = (False, _ref(rules, "tables.caption_font_cn~", "tables"), "", FIX_AUTO)
    spec["indent"] = (("none", 0.0), _ref(rules, "tables"), "", FIX_AUTO)
    return spec


def _table_note_spec(rules):
    tables = rules.get("tables") or {}
    typo = rules.get("typography") or {}
    body = typo.get("body") or {}
    layers = tables.get("note_layers") or [{}]
    first = layers[0] if isinstance(layers[0], dict) else {}
    size = first["size_pt"] if "size_pt" in first else DEFAULTS["note_size_pt"][0]
    mult, pt = _body_line(rules)
    line = {"mult": mult} if mult else {"pt": pt}
    spec = {}
    if body.get("font_cn"):
        spec["cn"] = (
            body.get("font_cn"),
            _ref(rules, "typography.body.font_cn", "typography.body"),
            "",
        )
    if size:
        spec["size"] = (
            size,
            _ref(rules, "tables.note_layers", "tables"),
            "（本刊未声明表注字号，取代码缺省值）" if "size_pt" not in first else "",
        )
    spec["latin"] = _latin_spec(rules, body)
    spec["align"] = ("left", _ref(rules, "tables.note_layers", "tables"), "", FIX_AUTO)
    spec["line"] = (
        line,
        _line_ref(rules, "typography.body", mult, pt, False),
        "",
        FIX_AUTO,
    )
    spec["indent"] = (("none", 0.0), _ref(rules, "tables.note_layers", "tables"), "", FIX_AUTO)
    return spec


def _figure_spec(rules):
    return {
        "align": ("center", _ref(rules, "figures"), "", FIX_AUTO),
        "line": ({"mult": 1.0}, _ref(rules, "figures"), "", FIX_AUTO),
        "indent": (("none", 0.0), _ref(rules, "figures"), "", FIX_AUTO),
    }
