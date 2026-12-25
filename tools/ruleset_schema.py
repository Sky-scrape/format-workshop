"""期刊规则集必填键与形态校验。

从 tools/render_from_ir.py 拆出：渲染器入口在动稿之前调用 missing_required_keys()
一次性报全所有缺失或形态不符的必填字段，避免渲染中途 KeyError / AttributeError 崩掉。
"""

RULESET_ERR_PREFIX = "[RULESET-INCOMPLETE]"

SECTION_NAMES = {
    "journal": "期刊", "typography": "版式", "headings": "标题",
    "blocks": "块声明", "page": "页面", "tables": "表格",
    "figures": "图", "citation": "引用",
}

# 字符串项查「键存在」；元组项是深一层断言：
#   "路径"                             键存在即可（不限形态）
#   (路径, "dict")                     键存在且为 dict
#   (路径, "num")                      键存在且为数值（排除 bool）
#   (路径, "str")                      键存在且为字符串
#   (路径, "list")                     键存在且为 list
#   (路径, "keys_when", 条件, *子键)    是 dict，且条件全满足时必须含这些子键
#   (路径, "each_keys", *子键)          是 list，每项都是 dict 且含这些子键
REQUIRED_RULE_KEYS = [
    ("journal.name_zh", "str"),
    ("typography.body.font_cn", "str"),
    ("typography.body.size_pt", "num"),
    ("typography.body.line_spacing", "dict"),
    ("typography.body.line_spacing", "keys_when", {"mode": "multiple"}, "value:num"),
    ("typography.body.first_line_indent_chars", "num"),
    ("typography.title", "dict"),
    ("headings.level1", "dict"),
    ("headings.levels", "each_keys", "str"),
    ("headings.levels", "levels_len"),
    ("blocks", "each_keys", "type"),
    ("page.size", "str"),
    ("page.size_mm.width", "num"),
    ("page.size_mm.height", "num"),
    ("page.margin_mm.top", "num"),
    ("page.margin_mm.bottom", "num"),
    ("page.margin_mm.left", "num"),
    ("page.margin_mm.right", "num"),
    ("tables.border_pt.top", "num"),
    ("tables.border_pt.header_bottom", "num"),
    ("tables.border_pt.bottom", "num"),
    ("tables.note_layers", "each_keys", "kind"),
    ("figures.note_layers", "each_keys", "kind"),
    ("citation", "dict"),
]

# 形态判定与报错用名。num 排除 bool（True 是 int 的子类）
_SHAPE_CHECK = {
    "dict": lambda v: isinstance(v, dict),
    "num": lambda v: isinstance(v, (int, float)) and not isinstance(v, bool),
    "str": lambda v: isinstance(v, str),
    "list": lambda v: isinstance(v, list),
}
_SHAPE_NAME = {"dict": "dict", "num": "数值", "str": "字符串", "list": "list"}


def _required_walk(rules, path):
    """沿点路径取节点；中途断掉或落成显式 null 返回 None。"""
    node = rules
    for key in path.split("."):
        if not isinstance(node, dict) or key not in node:
            return None
        node = node[key]
    return node


def missing_required_keys(rules):
    """返回规则集缺失或形态不符的必填键（点路径列表），一次报全。"""
    missing = []
    for item in REQUIRED_RULE_KEYS:
        if isinstance(item, str):
            path, kind, args = item, "exists", ()
        else:
            path, kind, args = item[0], item[1], item[2:]
        node = _required_walk(rules, path)
        if node is None:
            missing.append(path)
            continue
        if kind == "exists":
            continue
        if kind == "keys_when":
            cond, subkeys = args[0], args[1:]
            if isinstance(node, dict) and all(node.get(k) == v for k, v in cond.items()):
                for s in subkeys:
                    if s.endswith(":num"):
                        key, shape = s[:-4], "num"
                        if key not in node:
                            missing.append(f"{path}.{key}")
                        elif not _SHAPE_CHECK[shape](node[key]):
                            missing.append(f"{path}.{key} 形态不符：期望 {_SHAPE_NAME[shape]}")
                    elif s not in node:
                        missing.append(f"{path}.{s}")
        elif kind == "each_keys":
            if not isinstance(node, list):
                missing.append(f"{path} 形态不符：期望 {_SHAPE_NAME['list']}")
                continue
            for e in node:
                if isinstance(e, dict):
                    absent = tuple(s for s in args if s not in e)
                elif "str" in args:
                    absent = () if isinstance(e, str) else ("str",)
                else:
                    absent = args
                missing.extend(f"{path}[].{s}" for s in absent)
        elif kind == "levels_len":
            if not isinstance(node, list):
                continue
            max_level = _required_walk(rules, "headings.max_level")
            need = (max_level if isinstance(max_level, int) and not isinstance(max_level, bool)
                    else 1)
            if len(node) < need:
                missing.append(
                    f"headings.levels 条目不足：{len(node)} 项，"
                    f"需要 {need} 项（headings.max_level "
                    f"{'=' + str(max_level) if isinstance(max_level, int) and not isinstance(max_level, bool) else '未声明'}）"
                )
        elif not _SHAPE_CHECK[kind](node):
            missing.append(f"{path} 形态不符：期望 {_SHAPE_NAME[kind]}")
    return missing
