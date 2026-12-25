"""标题编号与参考文献编号的解析、剥离与格式化原语。

从 tools/render_from_ir.py 拆出，供渲染器（render_from_ir）与版式体检（preflight）
共同复用，保持“写出什么编号、就能剥回什么编号”的幂等口径一致。
"""

import re


def cn_numeral(n):
    """1→一、10→十、11→十一、21→二十一。

    按十进制位现算：10–19 以「十」起头并接个位，20–99 取十位数字 +「十」
    + 个位（个位为 0 则省），没有位数上限；100 及以上原样返回阿拉伯数字。
    """
    if n <= 0:
        return str(n)
    d = "零一二三四五六七八九"
    if n < 10:
        return d[n]
    if n < 20:
        return "十" + (d[n % 10] if n % 10 else "")
    if n < 100:
        return d[n // 10] + "十" + (d[n % 10] if n % 10 else "")
    return str(n)


def fill_level_template(tpl, n):
    """把编号模板里的序号换成第 n 个，中文数字与阿拉伯数字两种写法都认。

    模板是规则集 `headings.levels` 里的一项：「一、」「（一）」「1.」「（1）」。
    """
    if re.search(r"[一二三四五六七八九十]", tpl):
        return re.sub(r"[一二三四五六七八九十]+", cn_numeral(n), tpl, count=1)
    return re.sub(r"\d+", str(n), tpl, count=1)


def tpl_prefix_rx(tpl):
    """把目标刊的编号模板变成「剥除已有前缀」的正则。

    `1.` → `^\\d{1,3}\\.(?!\\d)`；`（1）` → `^[（(]\\d{1,3}[）)](?!\\d)`；
    `一、` → `^[一二三四五六七八九十]{1,3}、`。
    """
    if not tpl:
        return None
    marks = re.sub(r"[一二三四五六七八九十]+", "\x01", re.sub(r"\d+", "\x00", tpl))
    pat = re.escape(marks)
    pat = pat.replace(re.escape("\x00"), r"\d{1,3}")
    pat = pat.replace(re.escape("\x01"), r"[一二三四五六七八九十]{1,3}")
    pat = pat.replace("（", "[（(]").replace("）", "[）)]")
    return re.compile("^" + pat + r"\s*(?!\d)")


NUM_PREFIX = {
    1: re.compile(r"^[一二三四五六七八九十]{1,3}、\s*"),
    2: re.compile(r"^[（(][一二三四五六七八九十]{1,3}[）)]\s*"),
    3: re.compile(r"^\d{1,2}\s*[.．]\s*(?!\d)"),
    4: re.compile(r"^[（(]\d{1,2}[）)]\s*"),
}

NUM_PREFIX_NUM = {
    1: re.compile(r"^\d{1,2}(?:\s*[.．]\s*|\s+)(?!\d)"),
    2: re.compile(r"^\d{1,2}\.\d{1,2}\s*"),
    3: re.compile(r"^\d{1,2}\.\d{1,2}\.\d{1,2}\s*"),
    4: re.compile(r"^\d{1,2}\.\d{1,2}\.\d{1,2}\.\d{1,2}\s*"),
}


def strip_number_prefix(core, level, hd):
    """剥掉标题里已有的编号前缀，返回（正文, 是否剥掉了）。

    候选顺序：通用中文编号 → 通用数字编号 → 目标刊自己的模板形状。
    """
    for rx in (NUM_PREFIX.get(level), NUM_PREFIX_NUM.get(level),
               tpl_prefix_rx((hd.get("levels") or [None] * 4)[level - 1])):
        if rx is None:
            continue
        stripped = rx.sub("", core).strip()
        if stripped != core:
            return stripped, True
    return core, False


REF_NUM = re.compile(
    r"^(?P<open>[\[［〔【(（])?\s*(?P<num>\d{1,3})\s*(?P<close>[\]］〕】)）])?(?P<tail>[.．、]?)")


def ref_number_prefix(text):
    """识别参考文献条目开头的编号前缀，返回 (原文前缀, 序号) 或 (None, None)。"""
    m = REF_NUM.match(text)
    if not m or not m.group("num"):
        return None, None
    bracketed = bool(m.group("open") and m.group("close"))
    tail = m.group("tail")
    after = text[m.end("num"):m.end("num") + 1]
    if not (bracketed or tail or after.isspace()):
        return None, None
    trailing = re.match(r"\s*", text[m.end():]).group(0)
    return m.group(0) + trailing, int(m.group("num"))


def format_ref_number(fmt, num, space_after=None):
    """按模板把序号渲染成目标刊的编号写法，如 [1] / 〔1〕 / 1．"""
    if not fmt:
        return None
    open_ = close = tail = ""
    m = re.search(r"([\[［〔【(（])\s*1\s*([\]］〕】)）])", fmt)
    if m:
        open_, close = m.group(1), m.group(2)
    elif fmt.strip() in ("1．", "1.", "1、"):
        tail = fmt.strip()[1:]
    out = f"{open_}{num}{close}{tail}"
    if space_after:
        out += " "
    return out
