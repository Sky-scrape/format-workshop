"""Paper IR 交互式结构大纲与块类型纠偏模块。

只允许修正段落级块的语义类型（如将误判的「正文」改为「二级标题」或「表题」），
绝不修改任何 block["text"] 正文文字，严格遵守「正文零改写」底线。
表格、图片、公式等非纯段落对象在大纲中只读展示，禁止被改成段落类型。
"""

from __future__ import annotations

from collections import Counter
from copy import deepcopy

# 可交互纠偏的段落级块类型：(type_key, 中文展示名, 是否属于关键结构块)
EDITABLE_TYPES: tuple[tuple[str, str, bool], ...] = (
    ("title", "中文标题", True),
    ("subtitle", "副标题", True),
    ("authors", "作者署名", True),
    ("affiliations", "作者单位", True),
    ("abstract", "中文摘要", True),
    ("keywords", "中文关键词", True),
    ("classification_code", "分类号/标识码", True),
    ("english_title", "英文标题", True),
    ("english_abstract", "英文摘要", True),
    ("english_keywords", "英文关键词", True),
    ("heading1", "一级标题", True),
    ("heading2", "二级标题", True),
    ("heading3", "三级标题", True),
    ("heading4", "四级标题", True),
    ("body", "正文段落", False),
    ("table_caption", "表题", True),
    ("figure_caption", "图题", True),
    ("table_note", "表注/资料来源", True),
    ("references_heading", "参考文献标题", True),
    ("reference_item", "参考文献条目", False),
    ("acknowledgement", "致谢", True),
    ("appendix", "附录", True),
    ("front_matter", "前置未分类（待确认）", True),
)

EDITABLE_TYPE_KEYS = {k for k, _, _ in EDITABLE_TYPES}
TYPE_LABELS = {k: lbl for k, lbl, _ in EDITABLE_TYPES}
TYPE_LABELS.update({
    "table": "表格对象（只读）",
    "figure": "图片对象（只读）",
    "equation": "公式对象（只读）",
    "page_break": "分页符（只读）",
})
STRUCTURE_KEYS = {k for k, _, is_struct in EDITABLE_TYPES if is_struct}
NON_EDITABLE_TYPES = {"table", "figure", "equation", "page_break"}

_END_PUNCT = set("。！？.!?；;：:")


def _is_uncertain_block(block: dict) -> bool:
    """标记最值得用户复核的边界块：未分类前置块、AI 升级块、或疑似漏判标题的极短无句读正文。"""
    btype = block.get("type") or "body"
    if btype == "front_matter":
        return True
    if block.get("ai_upgraded") or block.get("ai_label"):
        return True
    if btype == "body":
        text = (block.get("text") or "").strip()
        if 2 <= len(text) <= 28 and text[-1] not in _END_PUNCT:
            return True
    return False


def outline_summary(ir: dict | None) -> dict:
    """将 Paper IR 整理为补录页交互式大纲视图数据。"""
    blocks = (ir or {}).get("blocks") or []
    items = []
    structure_count = 0
    uncertain_count = 0
    manual_count = 0

    for pos, b in enumerate(blocks):
        if not isinstance(b, dict):
            continue
        idx = b.get("idx", pos)
        btype = str(b.get("type") or "body")
        editable = btype not in NON_EDITABLE_TYPES and btype in EDITABLE_TYPE_KEYS
        raw_text = " ".join(str(b.get("text") or "").split())
        snippet = raw_text[:88] + ("…" if len(raw_text) > 88 else "")
        if not snippet and btype in NON_EDITABLE_TYPES:
            snippet = TYPE_LABELS.get(btype, btype)
        is_struct = btype in STRUCTURE_KEYS or btype in NON_EDITABLE_TYPES
        uncertain = editable and _is_uncertain_block(b)
        manual = bool(b.get("manual_type"))
        if is_struct:
            structure_count += 1
        if uncertain:
            uncertain_count += 1
        if manual:
            manual_count += 1
        items.append({
            "idx": idx,
            "type": btype,
            "label": TYPE_LABELS.get(btype, btype),
            "snippet": snippet or "（空段落）",
            "editable": editable,
            "is_structure": is_struct,
            "uncertain": uncertain,
            "manual": manual,
        })

    return {
        "items": items,
        "total": len(items),
        "structure_count": structure_count,
        "uncertain_count": uncertain_count,
        "manual_count": manual_count,
        "types": [{"value": k, "label": lbl} for k, lbl, _ in EDITABLE_TYPES],
    }


def apply_block_overrides(ir: dict, overrides: dict) -> tuple[dict, int]:
    """按 {idx: new_type} 批量更新 IR 块类型，绝不触碰 text 字段。返回 (new_ir, changed_count)。"""
    if not isinstance(ir, dict) or not isinstance(overrides, dict):
        return ir, 0

    norm_overrides: dict[int, str] = {}
    for raw_idx, raw_type in overrides.items():
        try:
            idx = int(raw_idx)
        except (TypeError, ValueError):
            continue
        t = str(raw_type or "").strip()
        if t in EDITABLE_TYPE_KEYS:
            norm_overrides[idx] = t

    if not norm_overrides:
        return deepcopy(ir), 0

    out = deepcopy(ir)
    blocks = out.get("blocks") or []
    changed = 0
    for pos, b in enumerate(blocks):
        if not isinstance(b, dict):
            continue
        idx = b.get("idx", pos)
        if idx not in norm_overrides:
            continue
        cur_type = str(b.get("type") or "body")
        if cur_type in NON_EDITABLE_TYPES:
            continue
        want = norm_overrides[idx]
        if cur_type != want:
            b["type"] = want
            b["manual_type"] = True
            changed += 1

    if changed:
        counts = Counter(
            str(b.get("type") or "body") for b in blocks if isinstance(b, dict)
        )
        stats = dict(out.get("stats") or {})
        for k in list(stats.keys()):
            if k in TYPE_LABELS or k in EDITABLE_TYPE_KEYS:
                stats.pop(k, None)
        stats.update(counts)
        out["stats"] = stats

    return out, changed
