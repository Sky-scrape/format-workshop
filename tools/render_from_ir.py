"""把 Paper IR 渲染成目标期刊格式，并输出审计报告。

实现选择：就地重排（打开原稿 → 逐段套目标格式 → 另存），而不是新建文档重新拼装。
原因：原稿里的图片、公式对象、脚注都带关系 ID，跨文档复制必然断链，
重建一个文档会静默丢失这些内容。

红线：正文与表格内的文字零改动。只改版式、编号、标签，且全部进审计报告。

用法：python tools/render_from_ir.py <ir.json> <ruleset.json> -o out.docx
"""

import argparse
import hashlib
import json
import re
import sys
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.table import Table
from lxml import etree
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# embeddable Python（_pth 模式）不会把脚本所在目录放进 sys.path——
# 这是它和常规解释器唯一的行为差异，绿色包里所有同目录 import 都会
# 因此失败。显式挂上，两种启动方式行为一致。
sys.path.insert(0, str(Path(__file__).resolve().parent))

from docx_meta import sanitize_docx
# 版式写入原语与缺省值只有一份（tools/docx_fmt.py）。这里 import 后转出同名
# API：preflight 与既有测试仍从 render_from_ir 取 DEFAULTS/set_run/set_hanging，
# 换实现不换入口。set_hanging 是 docx_fmt.set_hanging_indent 的别名（旧名）。
from docx_fmt import (  # 公开名，供 preflight/测试 import
    ALIGN, DEFAULTS, SDT_MAX_DEPTH,
    sdt_blocks as _sdt_blocks, set_chars_indent, set_hanging, set_hanging_indent, set_run,
)
import xmlsafe
import assume_groups
import text_norm

# 对齐方式的中文说法，只用于审计条目的说明文字，不是格式值
ALIGN_DESC = {"center": "居中", "left": "左对齐", "right": "右对齐", "both": "两端对齐"}

# 规则集用中文描述题注编号与标题的间隔，这里映射成实际空格
CAPTION_GAP = {"一字空": "  ", "半字空": " ", "两字空": "    ", "无间隔": ""}

# 规则集必填键校验已拆至 tools/ruleset_schema.py；此处保留同名转出以兼容既有 import。
from ruleset_schema import (  # noqa: E402
    REQUIRED_RULE_KEYS, RULESET_ERR_PREFIX, SECTION_NAMES, missing_required_keys,
)


# 缺省值表在 tools/docx_fmt.py：样板与交付稿必须共用同一源，
# 否则同一规则集会渲出两个字号/行距。这里只保留审计用的措辞函数。


def _fmt_default(v):
    return f"{v:g}" if isinstance(v, (int, float)) else f"「{v}」"


def presumed(keys):
    """缺省值标注：本条审计用到了哪些代码缺省，在 note 里自报家门。

    措辞是「缺省值」不是「推定值」：推定值专指规则集标了 measured:false 的
    取值（assumed() 负责），代码缺省不冒称推定（test_audit_traceable）。
    """
    if not keys:
        return ""
    why = "；".join(f"{DEFAULTS[k][1]} {_fmt_default(DEFAULTS[k][0])}" for k in keys)
    return f"，缺省值（{why}）"


# 标题编号原语已拆至 tools/numbering.py，语义块映射统一归口 tools/fields_registry.py；
# 此处保留同名转出以兼容 preflight 与既有测试。
from fields_registry import SEMANTIC  # noqa: E402
from numbering import (  # noqa: E402
    NUM_PREFIX, NUM_PREFIX_NUM, REF_NUM, cn_numeral, fill_level_template,
    format_ref_number, ref_number_prefix, strip_number_prefix, tpl_prefix_rx,
)


def reject_sig(text):
    """驳回键用的块文本指纹（改前文本的短哈希）。

    键若用「块序号|动作」，补录注入（apply_details 重排 body 子元素）会让
    全部序号平移，上一轮保存的 reject.json 在注入后的下一轮会驳到错误的块
    ——用户要保留的原文改动照常执行且无提示。指纹与块在文档里的位置无关；
    各轮渲染都从原稿重出，同一块的改前文本不变，键才真正跨轮恒定。
    """
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:12] if text else ""


class Audit:
    def __init__(self, rejects=None):
        self.items = []
        self.sec = "前置"
        # 驳回键 = 「块文本指纹|动作」（见 reject_sig）。指纹为空（取不到
        # 文本的块）退回「块序号|动作」；旧版保存的「块序号|动作」清单在
        # 序号未漂移时也继续被认（见 blocked），升级前的驳回决定不失效。
        self.rejects = set(rejects or [])
        # 逐块核对过的块数。报告要能回答「你没改的那些块，是看过还是漏了」——
        # 只列改动项，用户无从判断覆盖率；把核对总数报出来，才谈得上可审计。
        self.blocks_seen = 0

    @staticmethod
    def key(idx, action, sig=""):
        """审计条目 id／驳回键：有指纹用指纹，没有退回块序号。"""
        return f"{sig or idx}|{action}"

    def blocked(self, idx, action, sig=""):
        # 新键「块指纹|动作」与位置无关；旧键「块序号|动作」只在序号恰好
        # 没漂移时才命中——它本身不含文本信息，漂移场景无从迁移，认出
        # 多少算多少（好过整份作废）
        return (self.key(idx, action, sig) in self.rejects
                or f"{idx}|{action}" in self.rejects)

    def add(self, idx, btype, action, before="", after="", note="", rejected=False, rule="",
            changed=True, sig=""):
        """rule 是本条改动的依据，指向规则集里的具体字段（见 rules_ref.py）。

        结尾带 `~` 表示该键在部分规则集里可缺省，缺省时按代码内约定取值。

        changed=False 表示本条是「说明」而非「改动」（跳过、原样保留、域锁定）：
        它必须出现在报告里——「这里看过、但没动」和「这里漏了」是两件事——
        但不能计入改动数，否则报告自己就在虚报。

        sig 是驳回键的块文本指纹：可驳回动作的条目必须与 blocked() 用同一
        指纹，勾选框提交回来的 id 下一轮才命中同一块（见 reject_sig）。
        """
        self.items.append({"id": self.key(idx, action, sig), "idx": idx, "sec": self.sec,
                           "block": btype,
                           "action": action, "before": before, "after": after, "note": note,
                           "rule": rule, "rejected": bool(rejected), "changed": bool(changed)})


def fmt_snapshot(p):
    """取段落当前的版式状态，用于判断这次套版到底改没改东西。

    restyle 会动的每一项都要在快照里（字号、中西字体、加粗、字间距、行距值
    与规则、对齐、缩进、段前后距），否则「仅对齐变了」「仅缩进变了」的段落
    会被误判成没变化，审计漏记。
    run 范围与 restyle 同口径（段落自身的全部 run）：只看 p.runs 时，
    超链接里的 run 改了字号快照却看不见，审计会漏记这笔版式改动。
    hAnsi 也要进快照：set_run 写 ascii 时一并重写 hAnsi，不看它的话
    「仅 hAnsi 不同」的真改动就成了静默改动（同 table_snapshot 的做法）。
    """
    sizes, cns, latins, bolds, spacings, hansis = set(), set(), set(), set(), set(), set()
    for r in para_runs(p):
        cn_f, latin_f, sz, bold = run_style(r)
        if sz is not None:
            sizes.add(round(int(sz) / 2, 2))
        if cn_f:
            cns.add(cn_f)
        if latin_f:
            latins.add(latin_f)
        bolds.add(bold)
        hansi_f = run_hansi(r)
        if hansi_f:
            hansis.add(hansi_f)
        rpr = r.find(_W_RPR)
        sp = rpr.find(_W_SPACING) if rpr is not None else None
        if sp is not None:
            # 原样存 twips 字符串（set_run 写的就是这个刻度），往返零误差
            spacings.add(sp.get(_W_VAL))
    pf = p.paragraph_format
    ls = pf.line_spacing
    line = round(ls.pt, 2) if hasattr(ls, "pt") else (ls if isinstance(ls, (int, float)) else None)
    ppr = p._p.pPr
    ind_el = ppr.find(_W_IND) if ppr is not None else None
    ind = tuple(sorted(ind_el.attrib.items())) if ind_el is not None else None
    sb, sa = pf.space_before, pf.space_after
    return {"sizes": sizes, "cn": cns, "latin": latins, "bold": bolds, "hansi": hansis,
            "spacing": spacings,
            "line": line, "rule": pf.line_spacing_rule, "jc": p.alignment,
            "ind": ind,
            "sb": round(sb.pt, 2) if sb is not None else None,
            "sa": round(sa.pt, 2) if sa is not None else None}


def fmt_delta(before, after, target):
    """把「改了什么」写成一句话。没变化就只报目标值。

    行距的「值」与「规则」（固定值／最小值／倍数）算同一件事：只换规则
    不换值也是行距改动，不能拆成两条两个名字。
    """
    names = {"sizes": "字号", "cn": "中文字体", "latin": "西文字体", "bold": "加粗",
             "spacing": "字间距", "hansi": "西文字体(hAnsi)",
             "jc": "对齐", "ind": "缩进", "sb": "段前距", "sa": "段后距"}
    changed = [label for key, label in sorted(names.items()) if before[key] != after[key]]
    if (before["line"], before["rule"]) != (after["line"], after["rule"]):
        changed.append("行距")
    return (f"改{'、'.join(changed)} → {target}" if changed else target)


def restyle_audited(p, audit, idx, btype, action, target, rule, tp=None, **kw):
    """套版并按前后快照出审计条目：真的变了才记，与正文套版同一口径。

    之前 keywords、表注、标题、作者简介、文献条目这些分支的 restyle 不出
    审计条目——改了字体字号报告里一条没有（漏报）。统一走这里后，变了才
    出条目，本来就近规的对象不再虚报，同刊重跑审计不会重出一批假改动。
    note 写目标值（改动名由 fmt_delta 给出），rule 指向本次取值的规则集字段。
    """
    before = fmt_snapshot(p)
    restyle(p, **kw)
    after = fmt_snapshot(p)
    if before != after:
        audit.add(idx, btype, action, note=fmt_delta(before, after, target) + assumed(tp),
                  rule=rule)


def assumed(tp):
    """规则集标了 measured: false 的属于推定值，报告里必须说明。

    用户有权知道这个字号是期刊明文写的，还是我们照着别的刊推出来的。
    """
    return "，推定值（样本未实测）" if isinstance(tp, dict) and tp.get("measured") is False else ""


def clear_para_formatting(p, keep_numbering=True):
    """清掉段落上的直接版式（行距、缩进、对齐）。

    编号定义 w:numPr 默认保留：它挂着 Word 的自动编号，是看得见的内容，
    删了编号就无声消失，正文分支没有任何补偿。唯一的例外是标题分支——
    那里的编号会被重写成字面文字，留着自动编号反而双重编号。
    """
    ppr = p._p.get_or_add_pPr()
    for tag in ("w:spacing", "w:ind", "w:jc"):
        el = ppr.find(qn(tag))
        if el is not None:
            ppr.remove(el)
    if not keep_numbering:
        el = ppr.find(qn("w:numPr"))
        if el is not None:
            ppr.remove(el)


def head_line_pt(lv, size, body_line):
    """标题行距：规则集可用 line_multiple 指定倍数（如一级标题两倍行距）。

    倍数只在大于正文字号时生效——否则「20 磅固定值 + 22pt 标题」会重叠。
    正文用倍数行距（body_line 为 None）时这里也返回 None，由 restyle 按
    倍数设置，标题就不会被单独钉成固定值。
    """
    mult = lv.get("line_multiple")
    if mult:
        return max(body_line or 0, round(size * mult)) or None
    return body_line


def restyle(p, *, cn, latin, size, align, line_pt=None, indent=None, bold=None,
            before_pt=None, after_pt=None, letter_spacing=None, line_rule="exact",
            line_multiple=None, drop_numbering=False):
    clear_para_formatting(p, keep_numbering=not drop_numbering)
    if align:
        p.alignment = ALIGN[align]
    if line_multiple:
        # 规则集写「1.5 倍行距」时必须真的写成倍数（lineRule=auto）。
        # 折算成固定磅值看着差不多，但编辑在 Word 里一眼就看出不是「1.5 倍」。
        p.paragraph_format.line_spacing = line_multiple
    elif line_pt:
        p.paragraph_format.line_spacing = Pt(line_pt)
        if line_rule == "at_least":
            # 「固定值」会裁掉超出行高的内容（分式、积分、上下标、内嵌图），
            # 「最小值」只保底不封顶，视觉上一样，但不会被裁
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    # 前置区的段间距：标题、作者、摘要之间靠它撑开，否则 26pt 标题会与下一行贴死
    if before_pt is not None:
        p.paragraph_format.space_before = Pt(before_pt)
    if after_pt is not None:
        p.paragraph_format.space_after = Pt(after_pt)
    if indent:
        set_chars_indent(p, indent)
    # p.runs 看不见超链接、修订插入（w:ins）里的 run：漏套的后果是链接内
    # 文字保留旧字号，成品里一眼就能看出这两种字号。所以按段落自身的全部
    # 后代 run 套（范围与 fmt_snapshot 同口径）
    for r in para_runs(p):
        set_run(Run(r, p), cn=cn, latin=latin, size=size, bold=bold,
                letter_spacing=letter_spacing)


XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ---- 段落文字的物理视图 -------------------------------------------------
# python-docx 1.2.0 的 p.text 只聚合「直接子级的 w:r 与 w:hyperlink」，
# p.runs 只取直接子级的 w:r：超链接里的文字前者看得见、后者改不到；
# 修订插入（w:ins）与域结果里的文字两者都看不见。体检、改写、审计若
# 各用各的口径，就会出现「闸门放行、改写空转」的漏改。下面这组函数把
# 段落自身的全部后代 run（不下钻文本框与已删除内容）拆成物理单元，
# 供体检、改写与审计共用同一份文本。

_W_R = qn("w:r")
_W_RPR = qn("w:rPr")
_W_RFONTS = qn("w:rFonts")
_W_SZ = qn("w:sz")
_W_B = qn("w:b")
_W_VAL = qn("w:val")
_W_EASTASIA = qn("w:eastAsia")
_W_ASCII = qn("w:ascii")
_W_HANSI = qn("w:hAnsi")
_W_SPACING = qn("w:spacing")
_W_IND = qn("w:ind")
_W_T = qn("w:t")
_W_TAB = qn("w:tab")
_W_PTAB = qn("w:ptab")
_W_CR = qn("w:cr")
_W_BR = qn("w:br")
_W_TYPE = qn("w:type")
_W_TR = qn("w:tr")
_W_TC = qn("w:tc")
_W_TCPR = qn("w:tcPr")
_W_GRIDSPAN = qn("w:gridSpan")
_W_VMERGE = qn("w:vMerge")
_W_TBLBORDERS = qn("w:tblBorders")
_W_TCBORDERS = qn("w:tcBorders")
_W_P = qn("w:p")
_W_SPACE = qn("w:space")
_W_COLOR = qn("w:color")
_SKIP_RUN_CONTAINERS = frozenset((
    qn("w:drawing"), qn("w:pict"), qn("w:object"), qn("w:del"),
))
_SHAPE_GUARD = ("not(ancestor::w:drawing) and not(ancestor::w:pict)"
                " and not(ancestor::w:object) and not(ancestor::w:del)")


def para_runs(p):
    """段落自身的全部 w:r：含超链接、域结果、修订插入里的 run。"""
    root = p._p
    if not len(root):
        return []
    out = []
    stack = list(reversed(root))
    while stack:
        el = stack.pop()
        tag = el.tag
        if tag in _SKIP_RUN_CONTAINERS:
            continue
        if tag == _W_R:
            out.append(el)
        if len(el):
            stack.extend(reversed(el))
    return out


def text_units(p):
    """段落文字的物理单元 [(元素, 贡献字符)]，顺序即阅读顺序。

    w:t 贡献原文；w:tab 与 w:ptab 贡献制表符；换行型 w:br/w:cr 贡献
    换行符（列/页分隔的 br 不产生文字）——与 p.text 同一套字符映射，
    但覆盖它看不见的角落。这是后文所有替换的字符计数口径。
    """
    units = []
    for r in para_runs(p):
        for child in r:
            tag = child.tag
            if tag == _W_T:
                units.append((child, child.text or ""))
            elif tag == _W_TAB or tag == _W_PTAB:
                units.append((child, "\t"))
            elif tag == _W_CR:
                units.append((child, "\n"))
            elif tag == _W_BR:
                kind = child.get(_W_TYPE) or "textWrapping"
                units.append((child, "\n" if kind == "textWrapping" else ""))
    return units


def para_full_text(p):
    """段落聚合文本：text_units 的字符拼接。体检与改写都以它为准。"""
    return "".join(chars for _el, chars in text_units(p))


def block_text(el):
    """块的聚合文本；表格等非段落元素返回空串。"""
    if getattr(el, "_p", None) is None:
        return ""
    return para_full_text(el)


# 文字归域所有、本工具不动的域类型：
#   citation —— EndNote/Zotero 等插入的引文与文献表，文字归文献库
#   seq      —— Word 自动编号（图表序号、章节号），改了就与编号指令脱钩
#   toc      —— 目录域，条目由 Word 生成
# page / ref 类不在此列：页码与交叉引用不参与本工具的文本改写分支。
TEXT_OWNED_KINDS = {"citation", "seq", "toc"}


def text_locked(blk):
    """该块的文字是否归 Word 域所有，本工具只改版式、不改文字。

    这些块里的可见文字是域的「结果」，不是作者敲的 run。改了不会报错，
    但后果比格式不对严重：作者返修时在 EndNote 里加一篇文献，按 F9 更新，
    工具改过的文字被域重新生成覆盖回去，而条目与文献库的对应关系已经断了。
    """
    return any(f.get("kind") in TEXT_OWNED_KINDS for f in blk.get("fields") or ())


def locked_note(audit, blk, action, rule=""):
    """含域块的「没改」说明：把边界写进报告，别让用户以为工具漏了。

    这是 N 档条目（未改动任何内容）：不计入改动数，但必须出现——
    「这里我看见了、但我不能动」和「这里我没看见」是两件事。
    """
    kinds = sorted({f["kind"] for f in blk.get("fields") or ()
                    if f.get("kind") in TEXT_OWNED_KINDS})
    audit.add(blk["idx"], blk["type"], "含域，文字未改",
              note=f"原计划「{action}」；本段文字是 {'/'.join(kinds)} 类 Word 域的"
                   f"显示结果，改动会与域指令脱钩（Word 里按 F9 更新即回滚），"
                   f"故保留原样。版式仍按本刊要求套用",
              rule=rule, changed=False)


def _write_t(node, text):
    """写 w:t 文字；带首尾空白时补 xml:space，否则 Word 渲染时会修掉它。"""
    node.text = text
    if text[:1].isspace() or text[-1:].isspace():
        node.set(XML_SPACE, "preserve")


def replace_text(p, new_text):
    """替换段落文字，但保留公式、脚注引用这类非文字对象。

    不能用「删光 run 再塞一个新 run」的做法：段落里若有 OMML 公式或脚注引用，
    会被连对象一起删掉，而且删得悄无声息——文字看着对，公式没了。
    这里只改 w:t 文字节点，其余节点原样留着。

    范围取段落自身的全部文字节点：整段文字都在超链接里时 p.runs 是空的，
    按 p.runs 找不到节点就会另起一个 run，段落文字翻倍。被替换区里的
    制表符／换行一并删除，成品才与审计记的 after 逐字一致。
    """
    nodes, drop = [], []
    for el, _chars in text_units(p):
        if el.tag == qn("w:t"):
            nodes.append(el)
        else:
            drop.append(el)
    if not nodes:
        return p.add_run(new_text)

    _write_t(nodes[0], new_text)
    for node in nodes[1:]:
        node.text = ""
    for el in drop:
        el.getparent().remove(el)
    return None


def _set_run_italic(r, italic=True):
    """给一个 w:r 开/关斜体（同时写 i 与 iCs，中西文一起生效）。"""
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r.insert(0, rpr)
    for tag in ("w:i", "w:iCs"):
        el = rpr.find(qn(tag))
        if not italic:
            if el is not None:
                rpr.remove(el)
            continue
        if el is None:
            el = OxmlElement(tag)
            rpr.append(el)
        el.set(qn("w:val"), "1")


def replace_text_with_spans(p, new_text, spans):
    """替换整段文字，并给 spans 指定的区间加斜体（字体字号与颜色不动）。

    用于引用体系重排：英文刊的刊名/书名要斜体，而模板渲染出的只是纯文本。
    做法是先把整段文字写进首个文字节点（与 replace_text 同一套对象保留
    规则），再把这一个 run 按区间切成若干同格式 run，只给命中区间的副本
    加 w:i。区间为空时行为与 replace_text 完全一致。
    """
    replace_text(p, new_text)
    if not spans or not new_text:
        return
    owner = next((el for el, chars in text_units(p)
                  if el.tag == qn("w:t") and (el.text or "") == new_text), None)
    if owner is None:
        return
    run = owner.getparent()
    # 这个 run 里若有公式/图片/脚注引用之类的对象，切开再复制会重复对象；
    # 文献条目段落正常情况下只有 rPr + w:t，遇到异常结构就放弃斜体、保文字。
    if any(child is not owner and child.tag != qn("w:rPr") for child in run):
        return
    cuts = {0, len(new_text)}
    for s, e in spans:
        cuts.add(max(0, min(len(new_text), s)))
        cuts.add(max(0, min(len(new_text), e)))
    bounds = sorted(cuts)
    segments = []
    for s, e in zip(bounds, bounds[1:]):
        if s >= e:
            continue
        italic = any(a <= s and e <= b for a, b in spans)
        segments.append((new_text[s:e], italic))
    if len(segments) <= 1:
        return
    _write_t(owner, segments[0][0])
    _set_run_italic(run, segments[0][1])
    anchor = run
    for text, italic in segments[1:]:
        # lxml 元素直接深拷贝：不经过任何 XML 解析入口，XSD/实体层面零风险
        clone = deepcopy(run)
        for t in clone.findall(qn("w:t")):
            clone.remove(t)
        node = OxmlElement("w:t")
        _write_t(node, text)
        clone.append(node)
        _set_run_italic(clone, italic)
        anchor.addnext(clone)
        anchor = clone


def set_run_xml(r, cn=None, latin=None, size=None):
    """在原始 XML 层给一个 w:r 套字体字号。

    脚注部件不在 python-docx 的对象模型里，拿不到 Run 对象，只能直接改元素。
    """
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r.insert(0, rpr)
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    if cn:
        rf.set(qn("w:eastAsia"), cn)
    if latin:
        rf.set(qn("w:ascii"), latin)
        rf.set(qn("w:hAnsi"), latin)
    if size:
        for tag in ("w:sz", "w:szCs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rpr.append(el)
            el.set(qn("w:val"), str(round(size * 2)))


def run_style(r):
    """读一个 w:r 当前的中文/西文字体、字号（半磅）与加粗，用于判断是否真的需要改。"""
    rpr = r.find(_W_RPR)
    if rpr is None:
        return (None, None, None, None)
    rf = rpr.find(_W_RFONTS)
    sz = rpr.find(_W_SZ)
    b = rpr.find(_W_B)
    if b is None:
        bold = None
    else:
        val = b.get(_W_VAL)
        bold = val not in ("0", "false")
    sz_val = sz.get(_W_VAL) if sz is not None else None
    return (rf.get(_W_EASTASIA) if rf is not None else None,
            rf.get(_W_ASCII) if rf is not None else None,
            int(sz_val) if sz_val else None,
            bold)


def run_hansi(r):
    """读一个 w:r 的 hAnsi 字体。set_run 写 ascii 时会一并重写 w:hAnsi，
    快照不看它的话，「仅 hAnsi 不同」的真改动就成了静默改动。"""
    rpr = r.find(_W_RPR)
    if rpr is None:
        return None
    rf = rpr.find(_W_RFONTS)
    return rf.get(_W_HANSI) if rf is not None else None


def style_footnotes(doc, rules):
    """按规则集给脚注正文套字体字号，返回 (实际改动的条数, 目标描述)。

    期刊对脚注字号要求差异很大（这本 7.5pt、那本 9pt），而脚注部件独立于正文，
    正文套版碰不到它。不处理的话，成品正文合规、脚注字号还是稿件原来的——
    编辑一眼就看出来，报告却写着"已按规则集处理"。

    只统计**真的变了**的脚注：本来就合规的不进报告，否则"改为 7.5pt"这种话
    会出现在什么都没变的稿子上。

    返回 (改动条数, 目标描述, 未处理的外部脚注关系数)：TargetMode="External"
    的脚注关系没有可解析部件（访问 target_part 抛 ValueError，EXTFOOT），
    跳过并把数量交给调用方写进汇总。
    """
    tp = (rules.get("typography") or {}).get("footnote") or {}
    size, cn = tp.get("size_pt"), tp.get("font_cn")
    latin = tp.get("font_latin") or "Times New Roman"
    if not (size or cn):
        # 没声明脚注样式时也数一下外部关系，汇总照样要报（渲染不崩、有说明）
        return 0, "", sum(1 for rel in doc.part.rels.values()
                          if rel.reltype.endswith("/footnotes") and rel.is_external)

    changed = 0
    external = 0
    for rel in list(doc.part.rels.values()):
        if not rel.reltype.endswith("/footnotes"):
            continue
        if rel.is_external:
            external += 1
            continue
        try:
            blob = rel.target_part.blob
            xmlsafe.reject_dtd(blob)
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            root = etree.fromstring(blob, parser)
        except (etree.XMLSyntaxError, xmlsafe.UnsafeXml):
            continue

        touched = False
        for fn in root.findall(qn("w:footnote")):
            # 分隔符与续行符没有正文，不必动。判断依据是 w:type 与分隔符元素，
            # 不是 w:id：Word 只要求这两条带 type，id 用多少由写入它的软件决定。
            # WPS 存出来的稿子里分隔符是 id=4/5，而 id=0 是**正文脚注**
            # （作者信息那一条）。旧代码按 id<1 排除，正好把作者脚注跳过、
            # 反倒把分隔符改了字号。老式写法（只有 id 没有 type）靠 separator
            # 元素兜住。
            if (fn.get(qn("w:type"))
                    or fn.find(".//" + qn("w:separator")) is not None
                    or fn.find(".//" + qn("w:continuationSeparator")) is not None):
                continue

            before = [run_style(r) for r in fn.iter(qn("w:r"))]
            for r in fn.iter(qn("w:r")):
                set_run_xml(r, cn=cn, latin=latin, size=size)
            after = [run_style(r) for r in fn.iter(qn("w:r"))]

            if before != after:
                changed += 1
                touched = True

        if touched:
            rel.target_part._blob = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True)

    desc = f"{cn or ''} {size:g}pt".strip() if size else (cn or "")
    return changed, desc, external


def align_footnote_numbering(doc, rules, audit):
    """按规则集对齐 Word 的脚注编号格式与重编号范围（DESIGN §12.1）。

    只写文档级设置（settings.xml 的 w:footnotePr），不碰任何正文文字：
    - numbering.footnotes："①②③" → decimalEnclosedCircle，否则 decimal；
    - numbering.footnotes_scope："per_page" → eachPage，其余 → continuous。

    仅当稿件里真有脚注引用时动作。尾注不在此列——把尾注搬成页脚脚注会
    改动文档结构，仍属「需你处理」。本来已合规时不出审计条目。
    """
    body = doc.element.body
    if not list(body.iter(qn("w:footnoteReference"))):
        return
    num = rules.get("numbering") or {}
    want_fmt_txt = num.get("footnotes")
    want_scope = num.get("footnotes_scope")
    settings = doc.settings.element
    pr = settings.find(qn("w:footnotePr"))
    if pr is None:
        pr = OxmlElement("w:footnotePr")
        settings.insert_element_before(
            pr, "w:endnotePr", "w:compat", "w:docVars", "w:rsids",
            "m:mathPr", "w:attachedSchema", "w:themeFontLang",
            "w:clrSchemeMapping")

    def desc_fmt(val):
        return "①②③（圈号）" if val == "decimalEnclosedCircle" else "1,2,3（阿拉伯数字）"

    def desc_scope(val):
        return "每页重新编号" if val == "eachPage" else "全文连续编号"

    if want_fmt_txt:
        want = ("decimalEnclosedCircle"
                if any(c in want_fmt_txt for c in "①②③④⑤⑥⑦⑧⑨⑩") else "decimal")
        nf = pr.find(qn("w:numFmt"))
        cur = nf.get(qn("w:val")) if nf is not None else "decimal"
        if cur != want:
            if nf is None:
                nf = OxmlElement("w:numFmt")
                pr.append(nf)
            nf.set(qn("w:val"), want)
            audit.add(-2, "footnote", "脚注编号样式对齐",
                      note=f"{desc_fmt(cur)} → {desc_fmt(want)}；"
                           f"写 Word 脚注设置，正文与脚注文字未动",
                      rule="numbering.footnotes")

    if want_scope:
        want = "eachPage" if str(want_scope) == "per_page" else "continuous"
        nr = pr.find(qn("w:numRestart"))
        cur = nr.get(qn("w:val")) if nr is not None else "continuous"
        if cur != want:
            if nr is None:
                nr = OxmlElement("w:numRestart")
                pr.append(nr)
            nr.set(qn("w:val"), want)
            audit.add(-2, "footnote", "脚注重编号范围对齐",
                      note=f"{desc_scope(cur)} → {desc_scope(want)}；"
                           f"写 Word 脚注设置，脚注序号由 Word 生成",
                      rule="numbering.footnotes_scope")


def apply_word_style(p, doc, btype, rules, idx, audit):
    """规则集声明了 style_map 时，把段落套到对应的 Word 样式名。

    style_map 是语义块类型 → Word 样式名的映射（如 {"body": "Body Text",
    "heading1": "Heading 1"}）。只查表，代码不内置任何刊或语言的样式名。
    样式不存在时不临时造一个——那会让成品带着一份规则集没声明过的样式；
    声明了却找不到，就该在规则集/模板侧修，而不是由渲染器猜。
    """
    name = (rules.get("style_map") or {}).get(btype)
    if not name or not isinstance(p, Paragraph):
        return
    try:
        style = doc.styles[name]
    except KeyError:
        return
    before = p.style.name if p.style is not None else ""
    if before == name:
        return
    p.style = style
    audit.add(idx, btype, "套用 Word 样式",
              note=f"{before or '（无）'} → {name}；仅样式名，"
                   f"字号字体仍按规则集逐项写入",
              rule=f"style_map.{btype}")


def replace_prefix(p, old_len, new_prefix):
    """只改段落开头的 old_len 个字符，其余文字与格式原样保留。

    参考文献条目常带斜体刊名，整段重写会把这些格式一起抹平，所以这里
    逐个文字节点扣减，不重建段落。

    old_len 按 p.text 同一口径的聚合文本数出来（w:tab 占 1 字符、换行占
    1 字符），扣减也必须走同一口径：tab/br 是独立的物理节点、不在任何
    w:t 文本里，只按 w:t 扣字符会把多出来的账全扣到正文头上——
    「关键词\\t：数字金融」能被改成「关键词：\\t字金融」，凭空吃掉一个
    「数」字。现在落在前缀区里的 tab/br 随前缀一起删除，审计的 after
    与成品逐字一致。

    新前缀写回「原前缀所在的第一个文字节点」，因此继承的是前缀自己的
    字体与加粗：稿件里「摘要」两字常单独加粗，改成「内容摘要：」后仍是
    粗体标签，而正文那一段依旧不加粗。若把整段塞进第一个 run（旧做法），
    标签的粗体会传染给整段摘要——这正是转换后摘要整段变粗的原因。
    """
    remaining = old_len
    placed = False
    for el, chars in text_units(p):
        if remaining <= 0:
            break
        take = min(remaining, len(chars))
        if el.tag == qn("w:t"):
            if not placed:
                _write_t(el, new_prefix + chars[take:])
                placed = True
            else:
                _write_t(el, chars[take:])
        elif take:
            el.getparent().remove(el)   # 前缀区里的 tab/br 随前缀一起删
        remaining -= take


def replace_after(p, keep_len, new_text):
    """保留开头 keep_len 个字符（通常就是「关键词：」这类标签），其余整体替换。

    和 replace_text 的区别：新文字落在「正文所在的 run」里，而不是塞进第一个
    run。标签若是加粗的，用 replace_text 会把整段都变成粗体；这里只动标签
    之后的文字，标签与正文各自保有自己的格式。

    字符口径与 replace_prefix 相同：按聚合文本计数（w:tab 占 1、换行占 1），
    落在替换区里的 tab/br 一并删除，保留区里的原样留着。

    keep_len 恰好落在物理单元边界上时（标签独占一个加粗 run，或前缀归一刚把
    「关键词\\t：」合并成一个节点），新文字必须写进替换区第一个文字节点——
    只在跨界节点里写的话，边界对齐的段落没有任何节点进入「写」分支，
    整段正文会被静默清空。替换区没有文字节点时兜底另起一个 run。
    """
    remaining = keep_len
    placed = False
    for el, chars in text_units(p):
        if remaining > 0:
            take = min(remaining, len(chars))
            if take < len(chars):
                # tab/br 只占 0/1 个字符，跨界分支必是文字节点：
                # 保留属于标签的半截，新文字接在它后面
                _write_t(el, chars[:take] + new_text)
                placed = True
            remaining -= take             # 边界恰好落在单元末尾时整单元保留
            continue
        if el.tag == qn("w:t"):
            if placed:
                _write_t(el, "")
            else:
                _write_t(el, new_text)    # 新文字落在正文自己的 run，继承正文格式
                placed = True
        else:
            el.getparent().remove(el)     # 替换区里的 tab/br 随正文一起删
    if not placed:
        p.add_run(new_text)


INDENT_WS = re.compile(r"^[\t \u3000]+")
TRAILING_WS = re.compile(r"[\t \u3000]+$")
# N-05：全角字母数字转半角（Ａ-Ｚ ａ-ｚ ０-９）。只认这三段连续区，
# 不碰全角标点与全角空格——标点归 tools/text_norm.py 的 N-03/N-04 管。
FULLWIDTH_ALNUM = re.compile(r"[Ａ-Ｚａ-ｚ０-９]")


def strip_leading_indent(p):
    """删掉段首手工敲入的缩进空白（全角空格 U+3000、半角空格、制表符）。

    返回删除的字符数；段首没有缩进空白时返回 0。口径与 replace_prefix 相同
    （按聚合文本计数，前缀区里的 tab 物理节点随前缀一起删）；换行不算缩进
    空白，段首的 w:br 原样保留。这就是白名单 N-01 的段首版与 N-08 的落地。
    """
    m = INDENT_WS.match(para_full_text(p))
    if not m:
        return 0
    replace_prefix(p, m.end(), "")
    return m.end()


def _frag(text, limit=24):
    """审计条目用的片段：只动段首时，头部片段足以定位与核对。"""
    return text if len(text) <= limit else text[:limit] + "…"


def strip_leading_indent_audited(p, audit, idx, btype, indent):
    """段首缩进空格删除（N-01 段首＋N-08）：逐块进审计，可驳回。

    手工敲的段首空格与渲染器写入的首行缩进设置叠加就是双重缩进——手敲缩进
    的稿子每份都带着这个观感缺陷。删掉空格、缩进改由段落设置接管；驳回则
    保留原文，缩进设置照写（文字归文字，版式归版式），条目如实记「已驳回」。
    """
    before_txt = block_text(p)
    m = INDENT_WS.match(before_txt)
    if not m:
        return
    rule = "typography.body.first_line_indent_chars"
    sig = reject_sig(before_txt)
    if audit.blocked(idx, "段首缩进空格删除", sig):
        audit.add(idx, btype, "段首缩进空格删除", _frag(before_txt), _frag(before_txt),
                  f"已驳回：保留段首空格，首行缩进仍按 {indent:g} 字符设置",
                  rejected=True, rule=rule, sig=sig)
        return
    strip_leading_indent(p)
    audit.add(idx, btype, "段首缩进空格删除", _frag(before_txt), _frag(block_text(p)),
              f"删除段首 {m.end()} 个缩进空白（全角/半角空格、制表符），"
              f"首行缩进改由段落设置 {indent:g} 字符接管",
              rule=rule, sig=sig)


def strip_trailing_ws(p):
    """删掉段尾多余空白（N-01 段尾版），返回删除的字符数。

    从段落末尾倒着走物理文字单元：只删空格／制表符／全角空格，遇到真正的
    文字就停；段尾是 w:br 换行时不跨过去删上一行的空格（那不是段尾空白）。
    """
    m = TRAILING_WS.search(para_full_text(p))
    if not m:
        return 0
    need = m.end() - m.start()
    removed = 0
    for el, chars in reversed(text_units(p)):
        if need <= 0:
            break
        if not chars:
            continue
        if el.tag == qn("w:tab") or el.tag == qn("w:ptab"):
            if need:
                el.getparent().remove(el)
                need -= 1
                removed += 1
            continue
        if el.tag != qn("w:t"):
            break                    # 换行/对象：段尾到这里为止，不跨过去删
        take = min(len(chars), need)
        tail = chars[-take:]
        if tail.strip(" \t\u3000"):
            break
        _write_t(el, chars[:-take])
        need -= take
        removed += take
    return removed


def to_halfwidth_alnum(text):
    """N-05：只把全角字母数字转半角，其余字符原样返回。"""
    return "".join(chr(ord(c) - 0xFEE0) if FULLWIDTH_ALNUM.match(c) else c
                   for c in text)


def _change_frag(before, after, limit=30):
    """审计条目的前后片段：截在第一个差异附近，别只给段首。"""
    if len(before) <= limit and len(after) <= limit:
        return before, after

    def cut(s):
        return s if len(s) <= limit else s[:limit] + "…"

    if not before or not after:
        return cut(before), cut(after)
    pos = next((i for i, (a, b) in enumerate(zip(before, after)) if a != b),
               min(len(before), len(after)))
    start = max(0, pos - 8)
    end = start + limit
    return ("…" if start else "") + before[start:end] + ("…" if len(before) > end else ""), \
           ("…" if start else "") + after[start:end] + ("…" if len(after) > end else "")


_TEXT_NORM_NOTE = {
    "正文连续空格压缩": "两个及以上连续半角空格/制表符压成一个半角空格，其余字符未动",
    "数字与中文间空格删除": "删除中文与中文/数字之间的多余空格，中拉之间的空格保留",
    "中文标点半角转全角": "中文语境的半角逗号、分号、冒号、问号、叹号、括号转全角",
    "英文标点全角转半角": "英文语境的全角标点转半角，句读后补一个半角空格",
}


def normalize_body_chars_audited(p, blk, audit):
    """段尾空白删除（N-01 段尾）＋全角字母数字归一（N-05），逐条进审计。

    只用于 body/abstract/keywords（与段首缩进同一适用范围）。含 Word 域的
    段落一律不改：域结果的文字归域所有，改了会在 F9 更新时回滚并与文献库
    脱钩（与引用/编号路径同一条边界）。各条动作都是 B 档、各自可驳回。
    """
    idx, btype = blk["idx"], blk.get("type", "")
    if text_locked(blk):
        return
    before_txt = block_text(p)
    # N-02/N-06/N-03/N-04 的驳回键统一取「首尾空白规整后」的原文：这四条
    # 互不重叠，但前序动作是否被驳回会改变段首/段尾，键不能跟着漂移。
    base_sig = reject_sig(before_txt.strip("\t \u3000"))

    m = TRAILING_WS.search(before_txt)
    if m:
        # 驳回键取「去掉段首空白」后的文本：上一轮若驳回了段首缩进删除，
        # 本轮段首空格还在，键不能因此漂移（否则驳回决定只生效一次）。
        sig = reject_sig(before_txt.lstrip("\t \u3000"))
        # 片段截在末尾而不是段首：段尾改动若只截前 24 字，before == after，
        # 报告就看不到到底删了什么。
        b_frag, a_frag = _change_frag(before_txt, block_text(p))
        if audit.blocked(idx, "段尾空白删除", sig):
            audit.add(idx, btype, "段尾空白删除", b_frag, b_frag,
                      "已驳回：保留段尾空白",
                      rejected=True, rule="typography.body", sig=sig)
        else:
            strip_trailing_ws(p)
            b_frag, a_frag = _change_frag(before_txt, block_text(p))
            audit.add(idx, btype, "段尾空白删除", b_frag, a_frag,
                      f"删除段尾 {m.end() - m.start()} 个空白（空格/制表符/全角空格）",
                      rule="typography.body", sig=sig)

    # N-05 先跑：全角数字转半角后，N-06 才能识别「样本共 １２００ 个」这类
    # 中文与数字之间的空格。四条语境界定本身不依赖全角/半角数字。
    before_txt = block_text(p)
    new_txt = to_halfwidth_alnum(before_txt)
    if new_txt != before_txt:
        # 键在「首尾空白都规整后」的文本上算：段首缩进/段尾空白的驳回会改变
        # before_txt，不能让 N-05 的驳回决定随之失效。全角→半角本身不参与键，
        # 否则同一处改动的键会随「是否已归一半」漂移。
        sig = reject_sig(before_txt.strip("\t \u3000"))
        b_frag, a_frag = _change_frag(before_txt, new_txt)
        if audit.blocked(idx, "全角字母数字归一", sig):
            audit.add(idx, btype, "全角字母数字归一", b_frag, b_frag,
                      "已驳回：保留全角字母数字",
                      rejected=True, rule="typography.body", sig=sig)
        else:
            _apply_halfwidth_in_place(p)
            _, after_frag = _change_frag(before_txt, block_text(p))
            audit.add(idx, btype, "全角字母数字归一", b_frag, after_frag,
                      "全角字母数字（Ａ１）转半角（A1），其余字符原样保留",
                      rule="typography.body", sig=sig)

    # N-03/N-04/N-02/N-06（DESIGN §4.1，2026-11-15）：中英文语境的半全角
    # 标点、连续空白、中文与数字之间的空格。四条与守卫共用
    # tools/text_norm.py 的同一实现，逐块进审计、各自可驳回。标点先转、
    # 空白后收，转换后残留的空格才收得掉。
    for action, fn in text_norm.ACTIONS:
        # 空白类归一（N-02/N-06）只作用于正文：摘要与关键词里的连续空白
        # 可能是标签自身的排布（「[摘  要]」）或目标刊的分隔符（gjjryj 的
        # 两个空格），压掉会改掉结构性文字。标点与全角字母数字三类照常。
        if btype != "body" and action in ("正文连续空格压缩",
                                          "数字与中文间空格删除"):
            continue
        before_txt = block_text(p)
        target = fn(before_txt)
        if target == before_txt:
            continue
        b_frag, a_frag = _change_frag(before_txt, target)
        if audit.blocked(idx, action, base_sig):
            audit.add(idx, btype, action, b_frag, b_frag,
                      "已驳回：保留原文", rejected=True,
                      rule="typography.body", sig=base_sig)
            continue
        apply_text_edits(p, text_norm.edits_for(before_txt, target))
        _, after_frag = _change_frag(before_txt, block_text(p))
        audit.add(idx, btype, action, b_frag, after_frag,
                  _TEXT_NORM_NOTE[action], rule="typography.body", sig=base_sig)


def _apply_halfwidth_in_place(p):
    """把段落里每个 w:t 的全角字母数字就地转半角，run 格式一个不动。"""
    for el, chars in text_units(p):
        if el.tag == qn("w:t") and chars and FULLWIDTH_ALNUM.search(chars):
            _write_t(el, to_halfwidth_alnum(chars))


def apply_text_edits(p, edits):
    """把 [(start, end, 新文字)] 落回段落的物理文字节点。

    与 replace_prefix / rewrite_citations 同一计数口径（text_units 的聚合
    文字），但支持任意多处编辑：删除区间里的字符逐个扣掉，新文字落在命中
    起点所在的节点，继承该节点的字体。区间里的 tab/br 随文字一起删。
    编辑互不重叠（difflib 保证），因此按节点一次性重建即可。
    """
    if not edits:
        return
    nodes, pos = [], 0
    for el, chars in text_units(p):
        nodes.append({"el": el, "off": pos, "chars": chars})
        pos += len(chars)
    total = pos
    dels = [[] for _ in nodes]
    ins = [[] for _ in nodes]
    for start, end, new in edits:
        owner = next((i for i, n in enumerate(nodes)
                      if n["off"] <= start < n["off"] + len(n["chars"])), None)
        if owner is None and start >= total and nodes:
            owner = len(nodes) - 1
        if owner is not None and new:
            ins[owner].append((start - nodes[owner]["off"], new))
        for i, n in enumerate(nodes):
            s, e = n["off"], n["off"] + len(n["chars"])
            a, b = max(start, s), min(end, e)
            if a < b:
                dels[i].append((a - s, b - s))
    for i, n in enumerate(nodes):
        el, chars = n["el"], n["chars"]
        if not dels[i] and not ins[i]:
            continue
        if el.tag != qn("w:t"):
            el.getparent().remove(el)     # tab/br 落在编辑区间里，随文字删
            continue
        pieces = []
        for j, ch in enumerate(chars):
            for at, text in ins[i]:
                if at == j:
                    pieces.append(text)
            if any(a <= j < b for a, b in dels[i]):
                continue
            pieces.append(ch)
        for at, text in ins[i]:
            if at >= len(chars):
                pieces.append(text)
        _write_t(el, "".join(pieces))



def split_keywords(text, sep):
    """把标签后的关键词串切成词条。

    逗号、顿号、分号是明确的分隔符，总是切。空白分两等：目标分隔符本身
    就是空白时全部当分隔符；否则只有「连续两个以上的空白」或全角空格才
    算分隔符——英文词组「digital finance」里的单个空格是词间空格，把它
    当分隔符会把一个关键词凭空拆成两个，词条数说变就变。
    """
    pattern = (r"[\s,，;；、]+" if not (sep or "").strip()
               else r"(?:\s{2,}|\u3000|[,，;；、])+")
    return [x for x in re.split(pattern, text or "") if x]


# REF_NUM / ref_number_prefix / format_ref_number 已拆至 tools/numbering.py（顶部转出）。


def _grid_span(tc):
    """横向合并占几列（w:gridSpan 缺省为 1）。"""
    tcPr = tc.find(_W_TCPR)
    if tcPr is None:
        return 1
    el = tcPr.find(_W_GRIDSPAN)
    if el is None:
        return 1
    try:
        return max(1, int(el.get(_W_VAL)))
    except (TypeError, ValueError):
        return 1


def _vmerge_state(tc):
    """纵向合并状态：restart（起始）/ continue（续行空壳）/ None（不合并）。

    `w:vMerge` 没有 val 时按 OOXML 规范就是 continue——直接写 `<w:vMerge/>`
    的稿子很常见，漏了这条会把续行当成一个独立单元格。
    """
    tcPr = tc.find(_W_TCPR)
    if tcPr is None:
        return None
    el = tcPr.find(_W_VMERGE)
    if el is None:
        return None
    return "restart" if (el.get(_W_VAL) or "").lower() == "restart" else "continue"


def _table_grid(tbl):
    """把表格铺成 grid[row][col] = tc，纵向合并的续行回填成起始 tc。

    为什么必须铺开：三线表的栏目线是「表头区与表体区的分界」，而经管论文的
    表头经常跨两行（「变量类型」跨行、分组标题跨列）。按 row.cells 逐行判断
    `ri == 0` 时，跨行单元格的 tc 在第 0 行，而它的底边落在合并区底部——
    于是同一张表里一部分列的线画在第 0 行下、一部分画在合并区底部，线是断开的。
    """
    grid, starts = [], {}
    for r, tr in enumerate(tbl.findall(_W_TR)):
        row, col = [], 0
        for tc in tr.findall(_W_TC):
            span = _grid_span(tc)
            if _vmerge_state(tc) == "continue":
                # 回溯上一行同列的起始 tc；拿不到就用自己的（异常稿兜底）
                tc = starts.get((r - 1, col), tc)
            for k in range(span):
                starts[(r, col + k)] = tc
            row.extend([tc] * span)
            col += span
        grid.append(row)
    return grid


def _header_rows(grid):
    """表头区占几行。

    vMerge 的续行已在 _table_grid 里回填成起始 tc，所以「相邻两行出现同一个
    元素」就等价于「这里有一个跨行单元格」——这是判断表头跨几行最干净的依据，
    不必去猜字号或空行。

    上限取 len-1：栏目线是「表头与表体的分界」，全表都算表头的话这条线没有
    分隔对象，画出来只会和表格底线重叠。
    """
    if not grid:
        return 0
    n = 1
    for r in range(1, len(grid)):
        if set(grid[r - 1]) & set(grid[r]):
            n = r + 1
        else:
            break
    return min(n, max(1, len(grid) - 1))


def apply_table(table, bp, size_pt, cn, latin):
    tbl = table._tbl
    tblPr = tbl.tblPr
    for el in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(el)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        if edge in ("top", "bottom"):
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(int(bp[edge] * 8)))
        else:
            el.set(qn("w:val"), "none")
            el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)

    # 栏目线按「逻辑单元格的底边落在哪一行」来画，而不是按 ri == 0。
    # 合并单元格的边框只有起始 tc 上的算数（续行空壳的边框 Word 直接忽略），
    # 所以必须先铺成 grid、把续行回填成起始 tc，再判断底边位置。
    grid = _table_grid(tbl)
    n_header = _header_rows(grid)
    # 每个逻辑单元格占的行区间
    extent = {}
    for r, row in enumerate(grid):
        for tc in row:
            lo, hi = extent.get(tc, (r, r))
            extent[tc] = (min(lo, r), max(hi, r))

    seen = set()
    for row in grid:
        for tc in row:
            if tc in seen:
                continue
            seen.add(tc)
            tcPr = tc.get_or_add_tcPr()
            for el in tcPr.findall(qn("w:tcBorders")):
                tcPr.remove(el)
            # 底边正好落在表头区最后一行的，才画栏目线：跨行表头的单元格
            # 底边在合并区底部，正是"表头与表体之间"那条线该在的位置
            if extent[tc][1] == n_header - 1:
                tcb = OxmlElement("w:tcBorders")
                b = OxmlElement("w:bottom")
                b.set(qn("w:val"), "single")
                b.set(qn("w:sz"), str(int(bp["header_bottom"] * 8)))
                b.set(qn("w:space"), "0")
                b.set(qn("w:color"), "000000")
                tcb.append(b)
                tcPr.append(tcb)
            for p_el in tc.findall(qn("w:p")):
                for run in Paragraph(p_el, table).runs:
                    set_run(run, cn=cn, latin=latin, size=size_pt)


def table_snapshot(table):
    """三线表套版前后的状态：表级边框、单元格级边框、表内字体字号。

    apply_table 无条件重写的每一项都必须在快照里：边框除 val/sz 外还有
    w:space 与 w:color（统一重写为 0 与黑色），run 字体之外还有 w:hAnsi
    （set_run 写 ascii 时一并重写）——少看任何一样，「形状合规但颜色
    不同」这类真改动前后快照相同，成了静默改动，审计漏记。
    快照口径齐全后，本来就完全合规的三线表前后快照相同，不会在重跑时
    再报一次「表格重设为三线表」。
    """
    borders = {}
    el = table._tbl.tblPr.find(_W_TBLBORDERS)
    if el is not None:
        for child in el:
            ctag = child.tag
            local = ctag.rsplit("}", 1)[-1] if isinstance(ctag, str) and "}" in ctag else (
                ctag if isinstance(ctag, str) else etree.QName(child).localname
            )
            borders[local] = (child.get(_W_VAL),
                              child.get(_W_SZ),
                              child.get(_W_SPACE),
                              child.get(_W_COLOR))
    # 与 apply_table 同一套 grid 口径：合并单元格只按起始 tc 记一次。
    # 两边口径不一致的话，快照会记到 apply_table 根本没碰的续行空壳上，
    # 「已完全合规」的表格每次重跑都被判成改动。
    grid = _table_grid(table._tbl)
    cells, seen = [], set()
    for row in grid:
        for tc in row:
            if tc in seen:
                continue
            seen.add(tc)
            tcpr = tc.find(_W_TCPR)
            tcb = tcpr.find(_W_TCBORDERS) if tcpr is not None else None
            cb = tuple(sorted(
                (
                    (c.tag.rsplit("}", 1)[-1] if isinstance(c.tag, str) and "}" in c.tag
                     else (c.tag if isinstance(c.tag, str) else etree.QName(c).localname)),
                    c.get(_W_VAL), c.get(_W_SZ), c.get(_W_SPACE), c.get(_W_COLOR),
                )
                for c in tcb
            )) if tcb is not None else ()
            fonts = tuple((run_style(r), run_hansi(r))
                          for p_el in tc.findall(_W_P)
                          for r in para_runs(Paragraph(p_el, table)))
            cells.append((cb, fonts))
    return {"borders": borders, "cells": tuple(cells)}


def elem_of(blk, elems):
    """块 → 文档元素。

    sdt 内容控件里的块（parse_docx 下钻产出，带 sdt_pos）落在同槽位的元素
    列表里，按 sdt_pos 取。槽位编号仍与 body 子元素位置同源，消费端
    按 idx 定位的契约不破。列表里取不到（IR 与文档不配套）就返回 None，
    不猜位置——猜错就是套版错段。
    """
    el = elems.get(blk.get("idx"))
    if isinstance(el, list):
        pos = blk.get("sdt_pos")
        return el[pos] if isinstance(pos, int) and 0 <= pos < len(el) else None
    return el


def footnote_texts(doc):
    """脚注部件里的正文文本：脚注不在 body，正文体检看不见它。

    解析姿势与 style_footnotes 同一套（拒 DOCTYPE/ENTITY、不解析外部实体）。
    分隔符/续行符没有正文，跳过。
    """
    texts = []
    for rel in list(doc.part.rels.values()):
        if not rel.reltype.endswith("/footnotes"):
            continue
        if rel.is_external:
            # TargetMode="External" 的脚注关系（外部超链接式）没有可解析部件，
            # 访问 target_part 抛 ValueError（EXTFOOT 实测崩溃路径）——它也不
            # 可能藏编号引用，直接跳过
            continue
        try:
            blob = rel.target_part.blob
            xmlsafe.reject_dtd(blob)
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            root = etree.fromstring(blob, parser)
        except (etree.XMLSyntaxError, xmlsafe.UnsafeXml):
            continue
        for fn in root.findall(qn("w:footnote")):
            if (fn.get(qn("w:type"))
                    or fn.find(".//" + qn("w:separator")) is not None
                    or fn.find(".//" + qn("w:continuationSeparator")) is not None):
                continue
            t = "".join(n.text or "" for n in fn.iter(qn("w:t")))
            if t.strip():
                texts.append(t)
    return texts


def reorder_notes(elems, ir, rules, audit):
    """按目标刊的层序重排表注／图注。

    真实差异：国际金融研究是「资料来源 → 注」，金融研究是「注 → 资料来源」。
    稿件通常沿用其中一种，投另一本时必须换过来，否则读者看到的解释顺序是错的。
    """
    layers = {
        "table": [l["kind"] for l in rules["tables"]["note_layers"]],
        "figure": [l["kind"] for l in rules["figures"]["note_layers"]],
    }
    blocks = ir["blocks"]

    def kind_of(txt):
        if txt.startswith("数据来源"):
            return "data_source"
        if txt.startswith("资料来源"):
            return "source"
        if txt.startswith("注"):
            return "general"
        return "cell"

    for i, b in enumerate(blocks):
        if b["type"] not in ("table", "figure"):
            continue
        j = i + 1
        cap = None
        # 图题夹在插图和图注之间，收集图注时要先跳过它
        if b["type"] == "figure" and j < len(blocks) and blocks[j]["type"] == "figure_caption":
            cap = blocks[j]
            j += 1
        notes = []
        while j < len(blocks) and blocks[j]["type"] == "table_note":
            notes.append(blocks[j])
            j += 1
        if len(notes) < 2:
            continue
        rank = {k: n for n, k in enumerate(layers[b["type"]])}
        seq = [rank.get(kind_of(n["text"]), 99) for n in notes]
        if seq == sorted(seq):
            continue
        if audit.blocked(b["idx"], "表注／图注层序调整",
                         reject_sig(" / ".join(kind_of(n["text"]) for n in notes))):
            audit.add(b["idx"], b["type"], "表注／图注层序调整",
                      " / ".join(kind_of(n["text"]) for n in notes),
                      " / ".join(kind_of(n["text"]) for n in notes),
                      "已驳回：保持原层序", rejected=True,
                      rule=f"{b['type']}s.note_layers",
                      sig=reject_sig(" / ".join(kind_of(n["text"]) for n in notes)))
            continue
        if b["type"] == "table":
            anchor = elem_of(b, elems)._tbl
        else:
            anchor = elem_of(cap or b, elems)._p
        ordered = [n for _, n in sorted(zip(seq, notes), key=lambda x: x[0])]
        for n in notes:
            el = elem_of(n, elems)._p
            el.getparent().remove(el)
        cur = anchor
        for n in ordered:
            el = elem_of(n, elems)._p      # sdt 内的注也要能搬回（同上）
            cur.addnext(el)
            cur = el
        audit.add(b["idx"], b["type"], "表注／图注层序调整",
                  " / ".join(kind_of(n["text"]) for n in notes),
                  " / ".join(kind_of(n["text"]) for n in ordered),
                  rule=f"{b['type']}s.note_layers",
                  sig=reject_sig(" / ".join(kind_of(n["text"]) for n in notes)))


# 文献表排序体例：行为完全由规则集 citation.reference_list.sort 声明
# 决定。渲染器只实现 SORT_NOTE 里列出的声明；appearance 类保持条目原序不排；
# 声明不认识（或没声明）就宁可不排，note 如实说明——不再内置「中文在前、
# 英文在后」却冒用 citation.reference_list.sort 之名出审计。
APPEARANCE_SCHEMES = ("by_appearance_order", "by-appearance")
# 两种「中文优先」声明的中文键统一用 GB 序（一级字库即拼音序）实现：声明里的
# 「拼音序/字母序」对中文的可行实现就是它——码位序会把「周一」排到「张三」
# 前面，与声明的字面意思相反（note 描述的排序必须真的发生；措辞与实现
# 一致的原则不变，这里改的是实现而不是措辞迁就实现）
SORT_NOTE = {
    "cn-first-by-pinyin-then-en-by-alphabet":
        "中文按 GB 序（近似拼音）在前、英文按字母序在后",
    "cn-first-by-alphabet-then-en-by-alphabet":
        "中文按字母序（GB 序，近似拼音）在前、英文按字母序在后",
    "alphabetical": "条目按字母序排列",
}


def sort_key(entry, scheme):
    """按目标刊声明的排序体例给条目一个比较键。

    排序键完全由 scheme 决定，这里不内置「中文在前」的默认。中文键统一用
    GB2312 序近似（citation_ref.gb_sort_key）——环境里没有拼音库，码位序
    会把「周一」排到「张三」前面；GB 序的一级字库本身就是拼音序，两种
    「中文优先」声明的「拼音序/字母序」对中文都由它实现。英文键是姓氏的
    str.lower 键序。审计措辞见 SORT_NOTE，必须描述实际发生的排序。
    """
    name = entry["authors"][0] if entry["authors"] else ""
    if scheme == "alphabetical":
        # 全文键名：剥掉条目开头的 [n] 编号，整条按字母排（英文刊的声明）
        import citation_ref as cr
        return (cr.NUMBERED_PREFIX.sub("", entry["raw"]).lower(), entry["year"])
    if entry["lang"] == "cn":
        import citation_ref as cr
        return (0, cr.gb_sort_key(name), entry["year"])
    return (1, re.split(r"[\s,，]", name)[0].lower(), entry["year"])


def rewrite_citations(p, index, rules):
    """把段落里的编号引用改写成作者-年份，返回改写处数。

    命中在段落聚合文本上找（与 cr.check 完全同一口径），再按偏移量落回
    物理文字节点——引用横跨多个 run、藏在超链接或修订插入（w:ins）里时
    也改得到。改写落在命中起点所在的节点（继承该节点的字体），命中区里
    其余文字节点清空、tab/br 删除；各节点只按自己命中的区间重写自己的
    文本，节点之间互不覆盖。
    """
    import citation_ref as cr

    nodes, parts, pos = [], [], 0
    for el, chars in text_units(p):
        nodes.append((el, pos, chars))
        parts.append(chars)
        pos += len(chars)
    text = "".join(parts)

    # 多合一括号与分隔符来自规则集 citation.in_text（只消费作者-年份制刊物的
    # 声明，见 cr.in_text_style；编号制刊物的 bracket「[]」描述编号标注，不取），
    # 缺省回退全角——中文刊行为与硬编码时期逐字节一致（PB1）
    (open_b, close_b), sep = cr.in_text_style(rules)

    spans = []
    for m in cr.citation_spans(text):
        labels = []
        for n in cr.expand_numbers(m.group(1)):
            e = index.get(n)
            if not e or not e["year"]:
                labels = None
                break
            labels.append(cr.label_body(e, rules))
        if labels:
            spans.append((m.start(), m.end(), open_b + sep.join(labels) + close_b))
    if not spans:
        return 0

    # 每个命中的替换文字都落在命中起点所在的节点上
    owners = [next(el for el, off, chars in nodes if off <= s < off + len(chars))
              for s, _e, _r in spans]
    hits = 0
    for el, off, chars in nodes:
        mine = [(s - off, e - off, repl, owner is el)
                for (s, e, repl), owner in zip(spans, owners)
                if off < e and s < off + len(chars)]
        if not mine:
            continue
        if el.tag != qn("w:t"):
            el.getparent().remove(el)    # 命中区里的 tab/br 属于被替换的文字
            continue
        buf, cur = [], 0
        for local_s, local_e, repl, is_owner in mine:
            # 命中可以跨节点：本节点只认自己覆盖的那段（起点可能在本节点之前）
            local_s, local_e = max(local_s, 0), min(local_e, len(chars))
            buf.append(chars[cur:local_s])
            buf.append(repl if is_owner else "")
            cur = local_e
        buf.append(chars[cur:])
        _write_t(el, "".join(buf))
        owners_here = sum(1 for *_x, is_owner in mine if is_owner)
        hits += owners_here
        if owners_here:
            # 原稿若是上标引用，转成作者-年份后必须转回正常字号
            rpr = el.getparent().find(qn("w:rPr"))
            if rpr is not None:
                for va in rpr.findall(qn("w:vertAlign")):
                    rpr.remove(va)
    return hits


def apply_citation(doc, elems, ir, rules, audit):
    """正文编号引用 → 作者-年份，文献条目按目标刊体例重写并重排。

    只在用户勾选时调用（--citation）。这里会改写文字，触及产品红线，
    所以先跑双向校验：
      - 正文每个编号都要能定位到文献表某一条
      - 每条文献都要被正文引用过
    任一不满足就整批不转，把原因写进审计——引错文献比不转严重得多。
    """
    import citation_ref as cr

    refs = [(b["idx"], elem_of(b, elems)) for b in ir["blocks"]
            if b["type"] == "reference_item"]
    # 条目文字按聚合口径取：整条藏在超链接或修订插入里的条目 p.text 看不见
    refs = [(i, p) for i, p in refs if p is not None and block_text(p).strip()]
    if not refs:
        return

    # EndNote 插入的文献表是一整个 EN.REFLIST 域，条目的作者、年份、编号全在
    # 域结果里。重排它等于绕过文献库另写一份：作者返修时按 F9 更新，整表
    # 会按库里的旧数据重新生成，重排白做，还可能把已改的条目变成死文本。
    by_idx = {b["idx"]: b for b in ir["blocks"]}
    locked_refs = [i for i, _p in refs if text_locked(by_idx.get(i) or {})]
    if locked_refs:
        audit.add(-3, "citation", "条目重排（含域，已跳过）",
                  note=f"文献表 {len(locked_refs)} 条是文献管理软件的域结果，"
                       f"重排会与文献库脱钩（Word 里按 F9 更新即整表回滚），"
                       f"故保持原样；如需按本刊体例重排，请先在 EndNote/Zotero 里"
                       f"改输出样式后重新插入",
                  rule="citation.reference_list.templates", changed=False)
        return

    # 体例硬闸（P4-1）：引用重排只服务于声明了作者-年份体的目标刊。编号实引的
    # 刊（cjyj 等，citation.system=numbered）勾了也不转——编号映射再正确，交付
    # 稿的引用体例也是错的。判别只读规则集字段，代码不内置任何刊名；未声明
    # system 时同样不转（越线开关宁可不做，见 journal-schema §4）。
    system = ((rules or {}).get("citation") or {}).get("system") or ""
    if system != "author-year":
        why = ("该刊声明编号实引，不转" if system == "numbered"
               else f"该刊引用体例声明为「{system or '未声明'}」，仅 author-year 才转")
        audit.add(-3, "citation", "引用体系转换（已跳过）",
                  note=f"{why}（citation.system，正文编号引用与文献表保持原样）",
                  rule="citation.system", changed=False)
        return

    index = cr.build_index([block_text(p) for _, p in refs])
    body_paras = [(b["idx"], b["type"], elem_of(b, elems)) for b in ir["blocks"]
                  if b["type"] not in ("reference_item", "references_heading")
                  and hasattr(elem_of(b, elems), "text")]
    body_paras = [x for x in body_paras if x[2] is not None]

    # 体检与改写必须同一份文本：体检用 p.text、改写走直接 run 时，藏在
    # 超链接、修订插入里或横跨多个 run 的引用能过闸门却永远改不到，
    # 条目重排后残留编号指向错位的文献，审计里还没有漏改记录
    cited, problems = cr.check([block_text(p) for _, _, p in body_paras], index, rules)

    # fail-closed 的两道补充闸。这三类位置两头（体检、改写）都够不着，
    # 转换后必然出现指向错位/已改写条目的残留——整批不转，点名让人看得见。
    strays = cr.unnumbered_entries([block_text(p) for _, p in refs])
    if strays:
        problems.append("文献表有 {} 条不带 [n] 编号的条目：{}".format(
            len(strays), "；".join(s[:20] for s in strays[:3])))
    fn_hits = cr.footnote_citation_hits(footnote_texts(doc))
    if fn_hits:
        problems.append("脚注里出现编号引用 {}，条目重排会让它指向错位的条目".format(
            "、".join(m.group(0) for m in fn_hits[:3])))

    if problems:
        audit.add(-3, "citation", "引用体系转换（已跳过）",
                  note="；".join(problems[:4]) + ("…" if len(problems) > 4 else ""),
                  rule="citation.reference_list.must_require_bidirectional_match",
                  changed=False)
        return

    # ---- 正文引用点 ----
    for idx, btype, p in body_paras:
        old_text = block_text(p)
        if rewrite_citations(p, index, rules):
            audit.add(idx, btype, "正文引用改作者-年份", old_text, block_text(p),
                      "编号引用换写法，正文其余文字未动",
                      rule="citation.in_text")

    # ---- 数量语境的可疑样文本：不改写，但逐处报给人看 ----
    # 形似引用却紧邻量词/区间词的方括号（「调研对象为[90, 100]家企业」），
    # 转了是语义事故；不转也得让人知道这里有个原样保留的编号样文本。
    for idx, btype, p in body_paras:
        text = block_text(p)
        spans = cr.ambiguous_spans(text)
        if not spans:
            continue
        frags = []
        for m in spans[:3]:
            s = max(0, m.start() - 8)
            frags.append("…" + text[s:m.end() + 8].strip() + "…")
        audit.add(idx, btype, "编号样文本未转换",
                  note="形似引用但紧邻数量/区间说法，无法安全判定，原样保留："
                       + "；".join(frags),
                  rule="citation.in_text", changed=False)

    # ---- 文献条目重排体例并按目标刊排序 ----
    rewritten = []
    for idx, p in refs:
        num = next((n for n, e in index.items() if e["raw"] == block_text(p)), None)
        if num is None:
            continue
        entry = index[num]
        new, spans = cr.format_entry_with_spans(entry, rules)
        old = block_text(p)
        if not new or new == old:
            continue
        from_plugin = cr.entry_from_plugin(entry, rules)
        replace_text_with_spans(p, new, spans)
        rewritten.append((idx, p, entry))
        audit.add(idx, "reference_item",
                  "条目按样式插件重排" if from_plugin else "条目按目标刊体例重排",
                  old, new,
                  "类型、卷期页字段机器提取，请复核作者名与刊名"
                  + ("；斜体按样式插件或规则集声明" if spans else ""),
                  rule="citation.style_id" if from_plugin
                  else "citation.reference_list.templates")

    if rewritten:
        # 排序体例只由规则集声明决定：声明了渲染器实现的 scheme 才排；
        # appearance 类保持条目原序不排；声明不认识（或没声明）就宁可不排、
        # note 如实说明，绝不内置「中文在前、英文在后」冒充已排序。
        scheme = (((rules or {}).get("citation") or {}).get("reference_list")
                  or {}).get("sort") or ""
        if scheme in SORT_NOTE:
            ordered = sorted(rewritten, key=lambda x: sort_key(x[2], scheme))
            sort_note = SORT_NOTE[scheme]
            sort_rule = "citation.reference_list.sort"
        else:
            # appearance 类声明与未知/未声明声明都不排
            ordered = list(rewritten)
            sort_note = ("按声明保持正文引用出现序" if scheme in APPEARANCE_SCHEMES
                         else f"未支持的排序声明「{scheme or '未声明'}」，保持原序")
            sort_rule = ("citation.reference_list.sort" if scheme
                         else "citation.reference_list~")
        # 锚点必须选一个不会跟着搬家的元素：「参考文献」标题。若拿条目自己的
        # 前一个兄弟当锚点，那个兄弟可能也在待搬列表里，摘掉后整段条目就丢了。
        anchor = None
        for b in ir["blocks"]:
            if b["type"] == "references_heading":
                el = elem_of(b, elems)
                if el is None:
                    # IR 与文档失配时 elem_of 返回 None（按设计），换下一个
                    # 标题候选；在 None 上 break 会让 anchor 落进兜底
                    continue
                anchor = el._p
                break
        moving = {p._p for _, p, _e in ordered}
        if anchor is None:
            # 没有标题时的兜底：条目的文档前驱。ordered 是排序序而非文档序，
            # ordered[0] 的前驱完全可能是另一条待搬条目——不校验「不在待搬
            # 集合」就把锚点自己摘掉，整段文献表会以脱挂碎片的形式静默丢失。
            cand = ordered[0][1]._p.getprevious()
            if cand is not None and cand not in moving:
                anchor = cand
        if anchor is None:
            # 找不到安全的锚点：宁可不搬（条目文字已按目标刊体例重写，只是
            # 保持原文档序），审计如实说明——静默丢整段文献表比不排序严重
            audit.add(-4, "reference_item", "文献表排序",
                      note="找不到不会跟着搬家的锚点（IR 无可解析的文献表标题，"
                           "条目的文档前驱也在待搬集合），条目保持原文档序",
                      rule=sort_rule, changed=False)
            return
        for _, p, _e in ordered:
            p._p.getparent().remove(p._p)
        for _, p, _e in ordered:
            anchor.addnext(p._p)
            anchor = p._p
        changed = [x[0] for x in ordered] != [x[0] for x in rewritten]
        # 顺序没变（或声明不支持本就不排）时条目是零改动的说明——
        # changed=False，否则说明型条目虚报进改动数（见 Audit.add 约定）
        if changed or (scheme not in SORT_NOTE
                       and scheme not in APPEARANCE_SCHEMES):
            audit.add(-4, "reference_item", "文献表排序",
                      note=sort_note, rule=sort_rule, changed=changed)


class _RenderCtx:
    """单次渲染的共享上下文：集中存放从规则集解析出的正文基线参数与遍历状态。"""

    def __init__(self, doc, ir, rules, audit):
        self.doc = doc
        self.ir = ir
        self.rules = rules
        self.audit = audit

        body = rules["typography"]["body"]
        self.cn = body["font_cn"]
        self.latin = body.get("font_latin", "Times New Roman")
        self.size = body["size_pt"]

        ls = body["line_spacing"]
        self.line_mult = ls["value"] if ls.get("mode") == "multiple" else None
        self.line_pt = None if self.line_mult else (
            ls.get("value_pt") or ls.get("equivalent_exact_pt")
            or DEFAULTS["body_line_pt"][0]
        )
        self.line_rule = "at_least" if ls.get("mode") == "at_least" else "exact"
        self.line_def = (
            [] if (self.line_mult or ls.get("value_pt") or ls.get("equivalent_exact_pt"))
            else ["body_line_pt"]
        )
        self.line_desc = (
            f"{self.line_mult:g} 倍行距" if self.line_mult
            else f"行距 {self.line_pt:g}pt" + presumed(self.line_def)
        )
        self.indent = body["first_line_indent_chars"]
        self.hd = rules["headings"]
        self.lv1 = self.hd["level1"]

        # 一级标题起始号：introduction 编 1（多数刊）或 0（管理科学学报）
        self.sec_no = {1: self.hd.get("intro_number", 1) - 1, 2: 0, 3: 0, 4: 0}
        self.fm_index = 0


def _validate_ruleset_or_exit(rules, ruleset_path):
    """入口一次报全规则集必填键缺失或形态不符，避免渲染中途裸崩。"""
    missing = missing_required_keys(rules)
    if not missing:
        return
    rid = (rules.get("journal") or {}).get("id") or Path(ruleset_path).stem
    for ref in missing:
        path, sep, expect = ref.partition(" 形态不符：期望 ")
        sec = SECTION_NAMES.get(path.split(".")[0], path.split(".")[0])
        if sep:
            print(f"{RULESET_ERR_PREFIX} 规则集 {rid} 字段 {path} "
                  f"形态不符：期望 {expect}（章节 {sec}）", file=sys.stderr)
        else:
            print(f"{RULESET_ERR_PREFIX} 规则集 {rid} 缺少字段 {ref}"
                  f"（章节 {sec}）", file=sys.stderr)
    raise SystemExit(1)


def _apply_page_setup(doc, rules, audit):
    """遍历全部节统一纸张与页边距（容差 0.05mm，合规不重复出审计条目）。"""
    secs = list(doc.sections)

    def _off(cur, want):
        return cur is None or abs(cur.mm - want) > 0.05

    has_diff = any(
        _off(s.page_width, rules["page"]["size_mm"]["width"])
        or _off(s.page_height, rules["page"]["size_mm"]["height"])
        for s in secs
    ) or any(
        _off(getattr(s, f"{side}_margin"), rules["page"]["margin_mm"][side])
        for side in ("top", "bottom", "left", "right")
        for s in secs
    )
    if not has_diff:
        return

    for sec in secs:
        sec.page_width = Mm(rules["page"]["size_mm"]["width"])
        sec.page_height = Mm(rules["page"]["size_mm"]["height"])
        for side in ("top", "bottom", "left", "right"):
            setattr(sec, f"{side}_margin", Mm(rules["page"]["margin_mm"][side]))
    mg = rules["page"]["margin_mm"]
    mg_txt = "，".join(
        f"{cn_side}{mg[side]:g}"
        for side, cn_side in (("top", "上"), ("bottom", "下"), ("left", "左"), ("right", "右"))
    )
    audit.add(-1, "page", "页面设置",
              note=f"纸张 {rules['page']['size']}，页边距 {mg_txt} mm"
                   f"（应用于全部 {len(secs)} 节）",
              rule="page.margin_mm")


def _index_body_elements(doc):
    """建立 IR 槽位 idx → Paragraph / Table / sdt 展开列表映射。"""
    elems = {}
    for i, child in enumerate(doc.element.body):
        if child.tag == qn("w:p"):
            elems[i] = Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            elems[i] = Table(child, doc)
        elif child.tag == qn("w:sdt"):
            sdt_els, _unknown = _sdt_blocks(child.find(qn("w:sdtContent")))
            inner = [Paragraph(e, doc) if e.tag == qn("w:p") else Table(e, doc)
                     for e in sdt_els]
            if inner:
                elems[i] = inner
    return elems


def _render_front_matter(ctx, audit, blk, p):
    """前置区（文章标题、副标题、作者署名）套版。"""
    ctx.fm_index += 1
    t = blk["type"]
    txt = p.text.strip()
    title_tp = ctx.rules["typography"]["title"]
    sub_tp = ctx.rules["typography"].get("subtitle")
    s_def = []
    if sub_tp is None:
        sub_tp = {"font_cn": DEFAULTS["subtitle_font_cn"][0],
                  "size_pt": DEFAULTS["subtitle_size_pt"][0]}
        s_def = ["subtitle_font_cn", "subtitle_size_pt"]
    s_def.append("subtitle_line_mult")

    if ctx.fm_index == 1:
        t_def = [k for k, f in (("title_size_pt", "size_pt"),
                                ("title_font_cn", "font_cn")) if f not in title_tp]
        t_def.append("title_line_mult")
        sz = title_tp.get("size_pt", DEFAULTS["title_size_pt"][0])
        restyle_audited(
            p, audit, blk["idx"], t, "文章标题套版",
            f"{sz:g}pt，行距 {round(sz * DEFAULTS['title_line_mult'][0])}pt" + presumed(t_def),
            "typography.title" + ("~" if t_def else ""), tp=title_tp,
            cn=title_tp.get("font_cn", DEFAULTS["title_font_cn"][0]),
            latin=ctx.latin, size=sz,
            align="center", line_pt=round(sz * DEFAULTS["title_line_mult"][0]),
            bold=False,
            before_pt=round(sz * 0.2), after_pt=round(sz * 0.25),
            letter_spacing=title_tp.get("letter_spacing_pt"),
        )
    elif ctx.fm_index == 2 and txt.startswith(("——", "—", "-")):
        sz = sub_tp.get("size_pt", DEFAULTS["subtitle_size_pt"][0])
        restyle_audited(
            p, audit, blk["idx"], t, "副标题套版",
            f"{sz:g}pt" + presumed(s_def),
            "typography.subtitle~", tp=sub_tp,
            cn=sub_tp.get("font_cn", DEFAULTS["subtitle_font_cn"][0]),
            latin=ctx.latin, size=sz,
            align="center", line_pt=round(sz * DEFAULTS["subtitle_line_mult"][0]),
            bold=False, after_pt=round(sz * 0.2),
        )
    else:
        au = ctx.rules["typography"].get("authors") or {}
        asz = au.get("size_pt", ctx.size)
        al = au.get("align", "center")
        restyle_audited(
            p, audit, blk["idx"], t, "作者署名套版",
            f"{au.get('font_cn', ctx.cn)} {asz:g}pt {ALIGN_DESC[al]}"
            + presumed(["authors_line_mult"]),
            "typography.authors" if au else "typography.body~", tp=au,
            cn=au.get("font_cn", ctx.cn), latin=ctx.latin, size=asz,
            align=al,
            line_pt=max(ctx.line_pt or 0, round(asz * DEFAULTS["authors_line_mult"][0])),
            bold=False,
            before_pt=round(asz * 0.15), after_pt=round(asz * 0.9),
        )


def _render_table(ctx, audit, blk, p):
    """表格重设为三线表并记录边框与字号/西文字体差异。"""
    t = blk["type"]
    bp = ctx.rules["tables"]["border_pt"]
    tbl_def = "font_size_pt" not in ctx.rules["tables"]
    tbl_size = ctx.rules["tables"].get("font_size_pt", DEFAULTS["table_font_size_pt"][0])
    before_tbl = table_snapshot(p)
    apply_table(p, bp, tbl_size, ctx.cn, ctx.latin)
    after_tbl = table_snapshot(p)
    if before_tbl == after_tbl:
        return

    def b_shape(tb):
        return {k: v[:2] for k, v in tb["borders"].items()}

    def cb_shape(tb):
        return [tuple(c[:3] for c in cell[0]) for cell in tb["cells"]]

    def fonts_of(tb, part):
        return [[f[part] for f in cell[1]] for cell in tb["cells"]]

    bits = []
    if (b_shape(before_tbl) != b_shape(after_tbl)
            or cb_shape(before_tbl) != cb_shape(after_tbl)):
        n_old = sum(1 for cb, _f in before_tbl["cells"] if cb)
        bits.append(f"边框重设为三线表：顶/底 {bp['top']:g}/{bp['bottom']:g} 磅、"
                    f"栏目线 {bp['header_bottom']:g} 磅"
                    + (f"，清除原有 {n_old} 处单元格级边框" if n_old else ""))
    elif (before_tbl["borders"] != after_tbl["borders"]
          or [cell[0] for cell in before_tbl["cells"]]
          != [cell[0] for cell in after_tbl["cells"]]):
        bits.append("边框按三线表规范重写：颜色统一为黑色、间距归 0")
    border_bits = bool(bits)
    if fonts_of(before_tbl, 0) != fonts_of(after_tbl, 0):
        bits.append(f"表内文字改为 {tbl_size:g}pt"
                    + presumed(["table_font_size_pt"] if tbl_def else []))
    elif fonts_of(before_tbl, 1) != fonts_of(after_tbl, 1):
        bits.append(f"表内西文字体（hAnsi）统一为 {ctx.latin}")
    rule = ("tables.border_pt" if border_bits else
            "tables.font_size_pt" + ("~" if tbl_def else ""))
    audit.add(blk["idx"], t, "表格重设为三线表", note="；".join(bits), rule=rule)


def _render_figure(ctx, audit, blk, p):
    """图片段解除固定行距并居中。"""
    t = blk["type"]
    before_fmt = fmt_snapshot(p)
    clear_para_formatting(p)
    p.alignment = ALIGN["center"]
    p.paragraph_format.line_spacing = 1.0
    after_fmt = fmt_snapshot(p)
    if before_fmt != after_fmt:
        line_diff = (before_fmt["line"], before_fmt["rule"]) \
            != (after_fmt["line"], after_fmt["rule"])
        why = "固定行距会裁切内嵌图片，" if line_diff else ""
        audit.add(
            blk["idx"], t,
            "图片段解除固定行距" if line_diff else "图片段套版",
            note=why + fmt_delta(before_fmt, after_fmt, "单倍行距并居中"),
            rule="figures",
        )


def _render_references_heading(ctx, audit, blk, p):
    """文献表标题写法归一与套版。"""
    t = blk["type"]
    want = next((b.get("label") for b in ctx.rules["blocks"]
                 if b["type"] == "references" and b.get("label")), None)
    old = block_text(p)
    if want and old.strip() != want:
        sig = reject_sig(old)
        if audit.blocked(blk["idx"], "文献表标题归一", sig):
            audit.add(blk["idx"], t, "文献表标题归一", old, old,
                          "已驳回：保留原写法", rejected=True,
                          rule="blocks:references/label", sig=sig)
        elif text_locked(blk):
            locked_note(audit, blk, "文献表标题归一", "blocks:references/label")
        else:
            replace_text(p, want)
            audit.add(blk["idx"], t, "文献表标题归一", old, want, "仅改标题写法，条目未动",
                          rule="blocks:references/label", sig=sig)
    rh = ctx.rules["typography"].get("references_heading") or {}
    rh_size = rh.get("size_pt", ctx.lv1.get("size_pt") or ctx.size)
    rh_cn = rh.get("font_cn", ctx.lv1.get("font_cn", ctx.cn))
    restyle_audited(
        p, audit, blk["idx"], t, "文献表标题套版",
        f"{rh_cn} {rh_size:g}pt {ALIGN_DESC[rh.get('align', ctx.lv1.get('align', 'center'))]}",
        "typography.references_heading" if rh else "headings.level1",
        tp=rh,
        cn=rh_cn, latin=ctx.latin, line_multiple=ctx.line_mult,
        size=rh_size, align=rh.get("align", ctx.lv1.get("align", "center")),
        line_pt=head_line_pt(ctx.lv1, rh_size, ctx.line_pt), bold=False,
    )


def _render_semantic_block(ctx, audit, blk, p):
    """补录注入的语义块套版（SEMANTIC 映射源自 fields_registry）。"""
    t = blk["type"]
    key, align, bold = SEMANTIC[t]
    tp = ctx.rules["typography"].get(key) or ctx.rules["typography"]["body"]
    if t == "classification" and ctx.rules["typography"].get("classification"):
        tp = ctx.rules["typography"]["classification"]
        align = tp.get("align", align)
    sz = tp.get("size_pt", ctx.size)
    use_latin = ctx.latin
    ten = None
    if t == "english_title":
        ten = ctx.rules["typography"].get("title_en")
        if ten:
            tp = ten
            sz = ten.get("size_pt", sz)
            align = ten.get("align", align)
            bold = ten.get("bold", bold)
            use_latin = ten.get("font_latin", ctx.latin)
        else:
            sub = ctx.rules["typography"].get("subtitle") or {}
            sz = min(sz, sub.get("size_pt", sz))
    before = after = None
    if t == "english_title":
        before, after = round(sz * 0.9), round(sz * 0.15)
    elif t == "english_authors":
        after = round(sz * 0.6)
    sem_rule = (
        "typography.title_en" if (t == "english_title" and ten)
        else f"typography.{key}" if ctx.rules["typography"].get(key)
        else "typography.body"
    )
    restyle_audited(
        p, audit, blk["idx"], t, "补录块套版",
        f"{tp.get('font_cn', ctx.cn)} {sz:g}pt {ALIGN_DESC[align]}",
        sem_rule, tp=tp,
        cn=tp.get("font_cn", ctx.cn), latin=use_latin, size=sz, align=align,
        line_multiple=ctx.line_mult, line_pt=ctx.line_pt, bold=bold,
        before_pt=before, after_pt=after,
    )


def _render_heading(ctx, audit, blk, p):
    """各级标题重编号与套版。层级超出本刊上限时记说明并返回 False，回落正文套版。"""
    t = blk["type"]
    hd = ctx.hd
    level = blk.get("level") or int(t[-1])
    levels = hd.get("levels") or []
    max_level = hd.get("max_level") or len(levels)
    if level > max_level or len(levels) < level:
        audit.add(
            blk["idx"], t, "标题层级超出本刊",
            note=f"该刊只排到 {max_level} 级；本段按正文套版，编号不重写",
            changed=False,
            rule="headings.max_level" if "max_level" in hd else "headings",
        )
        return False

    old = block_text(p)
    numeric = str(hd.get("numbering", "")).startswith("numeric")
    core, _stripped = strip_number_prefix(old.strip(), level, hd)
    core_norm = re.sub(r"\s", "", core)
    sec_no = ctx.sec_no

    if numeric:
        if level == 1:
            sec_no[1] += 1
            sec_no[2] = sec_no[3] = sec_no[4] = 0
            nums = [sec_no[1]]
        elif level == 2:
            sec_no[2] += 1
            sec_no[3] = sec_no[4] = 0
            nums = [sec_no[1], sec_no[2]]
        elif level == 3:
            sec_no[3] += 1
            sec_no[4] = 0
            nums = [sec_no[1], sec_no[2], sec_no[3]]
        else:
            sec_no[4] += 1
            nums = [sec_no[1], sec_no[2], sec_no[3], sec_no[4]]
        it = iter(nums)
        head = re.sub(r"\d+", lambda _m, _it=it: str(next(_it)), levels[level - 1], count=len(nums))
        new = f"{head} {core}"
    elif level == 1:
        if core_norm in [re.sub(r"\s", "", s) for s in hd.get("unnumbered_sections", [])]:
            new = hd.get("intro_title_text", core)
        else:
            sec_no[1] += 1
            sec_no[2] = sec_no[3] = sec_no[4] = 0
            new = fill_level_template(levels[0], sec_no[1]) + core
    elif level == 2:
        sec_no[2] += 1
        sec_no[3] = sec_no[4] = 0
        new = fill_level_template(levels[1], sec_no[2]) + core
    elif level == 3:
        sec_no[3] += 1
        sec_no[4] = 0
        new = fill_level_template(levels[2], sec_no[3]) + core
    else:
        sec_no[4] += 1
        new = fill_level_template(levels[3], sec_no[4]) + core

    if new != old:
        sig = reject_sig(old)
        if audit.blocked(blk["idx"], "标题重新编号", sig):
            audit.add(blk["idx"], t, "标题重新编号", old, new,
                          "已驳回：保留原编号", rejected=True,
                          rule="headings.numbering", sig=sig)
        elif text_locked(blk):
            locked_note(audit, blk, "标题重新编号", "headings.numbering")
        else:
            replace_text(p, new)
            audit.add(blk["idx"], t, "标题重新编号", old, new,
                          "仅改编号前缀，标题文字未动",
                          rule="headings.numbering", sig=sig)
    if level == 1:
        audit.sec = core

    lv = ctx.lv1 if level == 1 else (hd.get(f"level{level}") or {})
    inline = level >= 4 and bool(lv.get("inline_with_body"))
    lv_cn = lv.get("font_cn") or ctx.cn
    lv_size = lv.get("size_pt") or ctx.size
    lv_al = lv.get("align") or ("center" if level == 1 else "left")
    if inline:
        restyle_audited(
            p, audit, blk["idx"], t, "标题套版",
            f"{ctx.cn} {ctx.size:g}pt，{ALIGN_DESC[lv_al]}（行内四级，按正文套版）",
            f"headings.level{level}~", tp=lv,
            cn=ctx.cn, latin=ctx.latin, size=ctx.size, align=lv_al,
            line_pt=ctx.line_pt, line_multiple=ctx.line_mult,
            indent=ctx.indent, bold=False, drop_numbering=True,
        )
    else:
        restyle_audited(
            p, audit, blk["idx"], t, "标题套版",
            f"{lv_cn} {lv_size:g}pt，{ALIGN_DESC[lv_al]}",
            "headings.level1" if level == 1 else f"headings.level{level}~", tp=lv,
            cn=lv_cn, latin=ctx.latin, size=lv_size, align=lv_al,
            line_pt=head_line_pt(lv, lv_size, ctx.line_pt),
            line_multiple=ctx.line_mult,
            indent=lv.get("indent_chars") if level > 1 else None,
            bold=lv.get("bold", False), drop_numbering=True,
        )
    return True


def _render_title(ctx, audit, blk, p):
    """显式 title 块防御性套版（外部直接构造 IR 时使用）。"""
    t = blk["type"]
    tp_t = ctx.rules["typography"]["title"]
    t_def = [k for k, f in (("title_size_pt", "size_pt"),
                            ("title_font_cn", "font_cn")) if f not in tp_t]
    t_def.append("title_line_mult")
    sz = tp_t.get("size_pt", DEFAULTS["title_size_pt"][0])
    restyle_audited(
        p, audit, blk["idx"], t, "文章标题套版",
        f"{sz:g}pt，行距 {round(sz * DEFAULTS['title_line_mult'][0])}pt" + presumed(t_def),
        "typography.title" + ("~" if t_def else ""), tp=tp_t,
        cn=tp_t.get("font_cn", DEFAULTS["title_font_cn"][0]), latin=ctx.latin,
        size=sz, align="center",
        line_pt=round(sz * DEFAULTS["title_line_mult"][0]), bold=False,
        before_pt=round(sz * 0.2), after_pt=round(sz * 0.25),
        letter_spacing=tp_t.get("letter_spacing_pt"),
    )


def _render_abstract_or_keywords(ctx, audit, blk, p):
    """摘要与关键词块的缩进清理、字符归一、标签/分隔符归一及套版。"""
    t = blk["type"]
    strip_leading_indent_audited(p, audit, blk["idx"], t, ctx.indent)
    source_before = block_text(p)
    if t == "abstract":
        normalize_body_chars_audited(p, blk, audit)
    want = next((b.get("label") for b in ctx.rules["blocks"]
                 if b["type"] == t and b.get("lang") == "zh" and b.get("label")), None)
    old = block_text(p)
    audit_before = source_before if t == "abstract" else old
    if want:
        m = re.match(r"^(内容摘要|内容提要|摘\s*要|提\s*要|关\s*键\s*词)\s*[:：]", old)
        if m and not old.startswith(want):
            sig = reject_sig(old)
            if audit.blocked(blk["idx"], "标签归一", sig):
                audit.add(blk["idx"], t, "标签归一", audit_before, block_text(p),
                              "已驳回：保留原标签", rejected=True,
                              rule=f"blocks:{t}/zh/label", sig=sig)
            else:
                replace_prefix(p, m.end(), want)
                audit.add(blk["idx"], t, "标签归一", audit_before, block_text(p),
                              "仅改标签前缀，正文文字未动",
                              rule=f"blocks:{t}/zh/label", sig=sig)

    sep = next((b.get("separator") for b in ctx.rules["blocks"]
                if b["type"] == "keywords" and b.get("lang") == "zh"), None)
    if t == "keywords" and sep and want and block_text(p).startswith(want):
        before_kw = block_text(p)
        items = split_keywords(before_kw[len(want):], sep)
        new_kw = want + sep.join(items)
        if new_kw != before_kw and len(items) >= 2:
            sig = reject_sig(before_kw)
            if audit.blocked(blk["idx"], "关键词分隔符归一", sig):
                audit.add(blk["idx"], t, "关键词分隔符归一", before_kw, new_kw,
                              "已驳回：保留原分隔符", rejected=True,
                              rule="blocks:keywords/zh/separator", sig=sig)
            else:
                replace_after(p, len(want), sep.join(items))
                audit.add(blk["idx"], t, "关键词分隔符归一", before_kw, block_text(p),
                              f"改为「{sep}」，共 {len(items)} 个关键词，词条文字未动",
                              rule="blocks:keywords/zh/separator", sig=sig)

    if t == "keywords":
        normalize_body_chars_audited(p, blk, audit)

    key = (
        ("abstract_en" if t == "abstract" else "keywords_en") if blk.get("lang") == "en"
        else ("abstract" if t == "abstract" else "keywords")
    )
    absp = ctx.rules["typography"].get(key) or ctx.rules["typography"].get("abstract") or {}
    abs_own_line = (absp.get("line_spacing") or {}).get("value_pt") \
        or (absp.get("line_spacing") or {}).get("equivalent_exact_pt")
    abs_ls = abs_own_line or ctx.line_pt
    abs_rule_mode = (absp.get("line_spacing") or {}).get("mode") == "at_least"
    abs_rule = (
        f"typography.{key}" if ctx.rules["typography"].get(key)
        else "typography.abstract" if ctx.rules["typography"].get("abstract")
        else "typography.body"
    )
    if not abs_own_line and ctx.line_def:
        abs_rule += "~"
    abs_line = (
        f"行距 {abs_ls:g}pt" + (presumed(ctx.line_def) if not abs_own_line else "")
        if abs_ls else ctx.line_desc
    )
    abs_target = f"{absp.get('font_cn', ctx.cn)} {absp.get('size_pt', ctx.size):g}pt，" + abs_line
    restyle_audited(
        p, audit, blk["idx"], t,
        "摘要套版" if t == "abstract" else "关键词套版",
        abs_target, abs_rule, tp=absp,
        cn=absp.get("font_cn", ctx.cn), latin=ctx.latin, line_multiple=ctx.line_mult,
        size=absp.get("size_pt", ctx.size), align="both", line_pt=abs_ls,
        line_rule="at_least" if abs_rule_mode else "exact", indent=ctx.indent,
    )


def _render_author_note(ctx, audit, blk, p):
    """文末作者简介套版。"""
    t = blk["type"]
    an = ctx.rules["typography"].get("author_note") or {}
    an_own_line = (an.get("line_spacing") or {}).get("value_pt")
    an_def = [] if an_own_line else ["author_note_line_mult"]
    sz = an.get("size_pt", ctx.size)
    an_ls = an_own_line or round(sz * DEFAULTS["author_note_line_mult"][0], 1)
    lab = (next((b.get("label") for b in ctx.rules["blocks"]
                 if b["type"] == "author_note"), "") or "作者简介").strip()
    an_rule = ("typography.author_note" if an else "typography.body") + ("~" if an_def else "")
    if p.text.strip() == lab:
        restyle_audited(
            p, audit, blk["idx"], t, "作者简介套版",
            f"{an.get('label_font_cn', DEFAULTS['author_note_label_font_cn'][0])} {sz:g}pt"
            + presumed(an_def),
            an_rule, tp=an,
            cn=an.get("label_font_cn", DEFAULTS["author_note_label_font_cn"][0]),
            latin=ctx.latin, size=sz,
            align=an.get("heading_align", "left"), line_pt=an_ls,
            indent=an.get("heading_indent_chars") or ctx.indent,
        )
    else:
        restyle_audited(
            p, audit, blk["idx"], t, "作者简介套版",
            f"{an.get('font_cn', ctx.cn)} {sz:g}pt" + presumed(an_def),
            an_rule, tp=an,
            cn=an.get("font_cn", ctx.cn), latin=ctx.latin, size=sz,
            align="both", line_pt=an_ls, indent=ctx.indent,
        )


def _render_reference_item(ctx, audit, blk, p):
    """参考文献条目编号归一、悬挂/首行缩进及套版。"""
    t = blk["type"]
    rl = ctx.rules["citation"].get("reference_list", {})
    hang = rl.get("hanging_indent_chars")

    old_prefix, num = ref_number_prefix(block_text(p))
    if old_prefix is not None:
        new_prefix = format_ref_number(rl.get("number_format"), num, rl.get("space_after_number"))
        if new_prefix and new_prefix.rstrip() != old_prefix.rstrip():
            before_txt = block_text(p)
            sig = reject_sig(before_txt)
            if audit.blocked(blk["idx"], "文献条目编号归一", sig):
                audit.add(blk["idx"], t, "文献条目编号归一", before_txt, before_txt,
                              "已驳回：保留原编号写法", rejected=True,
                              rule="citation.reference_list.number_format", sig=sig)
            elif text_locked(blk):
                locked_note(audit, blk, "文献条目编号归一",
                            "citation.reference_list.number_format")
            else:
                replace_prefix(p, len(old_prefix), new_prefix)
                audit.add(blk["idx"], t, "文献条目编号归一", before_txt, block_text(p),
                              f"编号写法改为 {new_prefix.strip()}，条目内容未动",
                              rule="citation.reference_list.number_format", sig=sig)

    ref_tp = ctx.rules["typography"].get("references") or {}
    r_size = ref_tp.get("size_pt", ctx.size)
    ref_ls = ref_tp.get("line_spacing") or {}
    ref_own_line = ref_ls.get("value_pt") or ref_ls.get("equivalent_exact_pt")
    ref_line = ref_own_line or ctx.line_pt
    before_fmt = fmt_snapshot(p)
    restyle(p, cn=ref_tp.get("font_cn", ctx.cn), latin=ctx.latin, size=r_size,
            line_multiple=ctx.line_mult, align="both", line_pt=ref_line, indent=None, bold=False)
    if ref_tp.get("line_single"):
        p.paragraph_format.line_spacing = 1.0
    if hang:
        set_hanging(p, hang)
    elif rl.get("indent_chars"):
        set_chars_indent(p, rl["indent_chars"])
    after_fmt = fmt_snapshot(p)

    ind_dedicated = False
    if before_fmt["ind"] != after_fmt["ind"]:
        if hang:
            audit.add(blk["idx"], t, "参考文献悬挂缩进", after=f"{hang:g} 字符",
                          rule="citation.reference_list.hanging_indent_chars")
            ind_dedicated = True
        elif rl.get("indent_chars"):
            audit.add(blk["idx"], t, "参考文献缩进", after=f"{rl['indent_chars']:g} 字符",
                          rule="citation.reference_list.indent_chars")
            ind_dedicated = True
    if ind_dedicated:
        before_fmt["ind"] = after_fmt["ind"]
    if before_fmt != after_fmt:
        if ref_tp.get("line_single"):
            ref_desc = "单倍行距"
        elif ref_line:
            ref_desc = f"行距 {ref_line:g}pt" + (presumed(ctx.line_def) if not ref_own_line else "")
        else:
            ref_desc = ctx.line_desc
        ref_rule = ("typography.references" if ref_tp else "typography.body") \
            + ("~" if (not ref_own_line and ctx.line_def) else "")
        audit.add(
            blk["idx"], t, "参考文献条目套版",
            note=fmt_delta(before_fmt, after_fmt,
                           f"{ref_tp.get('font_cn', ctx.cn)} {r_size:g}pt，{ref_desc}"),
            rule=ref_rule,
        )


def _render_caption(ctx, audit, blk, p):
    """表题与图题间隔归一及套版。"""
    t = blk["type"]
    tables_cfg = ctx.rules["tables"]
    size_cap = tables_cfg.get("caption_size_pt", ctx.size)
    cap_font_def = "caption_font_cn" not in tables_cfg
    font_cap = tables_cfg.get("caption_font_cn", DEFAULTS["caption_font_cn"][0])
    gap_kind = (tables_cfg.get("caption_gap")
                or (ctx.rules.get("figures") or {}).get("caption_gap")
                or DEFAULTS["caption_gap"][0])
    pad = CAPTION_GAP.get(gap_kind, "  ")
    gap_rule = (
        "tables.caption_gap" if "caption_gap" in tables_cfg
        else "figures.caption_gap" if "caption_gap" in (ctx.rules.get("figures") or {})
        else "tables.caption_gap~"
    )
    m = re.match(r"^(表|图)\s*(\d+)\s*(.*)$", block_text(p).strip())
    if m:
        old_cap = block_text(p)
        new_cap = f"{m.group(1)}{m.group(2)}{pad}{m.group(3)}".rstrip()
        if new_cap != old_cap:
            sig = reject_sig(old_cap)
            if audit.blocked(blk["idx"], "题注归一", sig):
                audit.add(blk["idx"], t, "题注归一", old_cap, new_cap,
                              "已驳回：保留原题注", rejected=True, rule=gap_rule, sig=sig)
            elif text_locked(blk):
                locked_note(audit, blk, "题注归一", gap_rule)
            else:
                replace_text(p, new_cap)
                audit.add(blk["idx"], t, "题注归一", old_cap, new_cap,
                              f"编号与标题间隔改为「{gap_kind}」，题注文字未动",
                              rule=gap_rule, sig=sig)
    cap_def = (["caption_font_cn"] if cap_font_def else []) + (["body_line_pt"] if ctx.line_def else [])
    cap_rule = "tables.caption_size_pt~" if (cap_def or "caption_size_pt" not in tables_cfg) else "tables.caption_size_pt"
    restyle_audited(
        p, audit, blk["idx"], t, "题注套版",
        f"{font_cap} {size_cap:g}pt 居中" + presumed(cap_def),
        cap_rule,
        cn=font_cap, latin=ctx.latin, size=size_cap, align="center",
        line_multiple=ctx.line_mult, line_pt=ctx.line_pt, bold=False,
    )


def _render_table_note(ctx, audit, blk, p):
    """表注套版。"""
    t = blk["type"]
    nl = ctx.rules["tables"].get("note_layers") or [{}]
    note_def = ["note_size_pt"] if (not nl[0] or "size_pt" not in nl[0]) else []
    note_sz = nl[0].get("size_pt", DEFAULTS["note_size_pt"][0])
    restyle_audited(
        p, audit, blk["idx"], t, "表注套版",
        f"{ctx.cn} {note_sz:g}pt 左对齐" + presumed(note_def),
        "tables.note_layers" + ("~" if (note_def or not ctx.rules["tables"].get("note_layers")) else ""),
        tp=nl[0],
        cn=ctx.cn, latin=ctx.latin, size=note_sz, align="left",
        line_pt=ctx.line_pt, line_multiple=ctx.line_mult,
    )


def _render_equation(ctx, audit, blk, p):
    """独立公式段改最小值行距，避免固定行距裁切分式与上下标。"""
    t = blk["type"]
    before_fmt = fmt_snapshot(p)
    restyle(p, cn=ctx.cn, latin=ctx.latin, size=ctx.size, align=None,
            line_pt=ctx.line_pt, line_multiple=ctx.line_mult, line_rule="at_least")
    after_fmt = fmt_snapshot(p)
    if before_fmt != after_fmt:
        tgt = ("行距随正文倍数设置" if ctx.line_mult
               else f"行距最小值 {ctx.line_pt:g}pt" + presumed(ctx.line_def))
        audit.add(
            blk["idx"], t, "公式段行距",
            note=fmt_delta(before_fmt, after_fmt, tgt) + "：固定值会裁掉分式与上下标",
            rule="typography.body" + ("~" if ctx.line_def else ""),
        )


def _render_body_fallback(ctx, audit, blk, p):
    """正文及回落块的字符归一与正文套版。"""
    t = blk["type"]
    if t == "body":
        strip_leading_indent_audited(p, audit, blk["idx"], t, ctx.indent)
        normalize_body_chars_audited(p, blk, audit)
    before_fmt = fmt_snapshot(p)
    restyle(p, cn=ctx.cn, latin=ctx.latin, size=ctx.size, align="both",
            line_pt=ctx.line_pt, indent=ctx.indent,
            line_multiple=ctx.line_mult, line_rule=ctx.line_rule)
    after_fmt = fmt_snapshot(p)
    if before_fmt != after_fmt:
        audit.add(
            blk["idx"], t, "正文套版",
            note=fmt_delta(before_fmt, after_fmt, f"{ctx.cn} {ctx.size:g}pt，{ctx.line_desc}"),
            rule="typography.body" + ("~" if ctx.line_def else ""),
        )


def _render_block(ctx, audit, blk, p):
    """按块类型分发到对应的排版处理器。"""
    t = blk["type"]
    apply_word_style(p, ctx.doc, t, ctx.rules, blk["idx"], audit)

    if t == "front_matter":
        _render_front_matter(ctx, audit, blk, p)
    elif t == "table":
        _render_table(ctx, audit, blk, p)
    elif isinstance(p, Table):
        audit.add(
            blk["idx"], t, "公式（伪表格）原样保留",
            note="1 行表格排版的公式与编号不做改动，避免拆散公式对象与编号的对应关系",
            changed=False,
        )
    elif t == "figure":
        _render_figure(ctx, audit, blk, p)
    elif t == "references_heading":
        _render_references_heading(ctx, audit, blk, p)
    elif t in SEMANTIC:
        _render_semantic_block(ctx, audit, blk, p)
    elif t in ("heading1", "heading2", "heading3", "heading4"):
        if not _render_heading(ctx, audit, blk, p):
            _render_body_fallback(ctx, audit, blk, p)
    elif t == "title":
        _render_title(ctx, audit, blk, p)
    elif t in ("abstract", "keywords"):
        _render_abstract_or_keywords(ctx, audit, blk, p)
    elif t == "author_note":
        _render_author_note(ctx, audit, blk, p)
    elif t == "reference_item":
        _render_reference_item(ctx, audit, blk, p)
    elif t in ("table_caption", "figure_caption"):
        _render_caption(ctx, audit, blk, p)
    elif t == "table_note":
        _render_table_note(ctx, audit, blk, p)
    elif t == "equation":
        _render_equation(ctx, audit, blk, p)
    else:
        _render_body_fallback(ctx, audit, blk, p)


def _finalize_and_write_outputs(doc, ir, rules, audit, rejects, out):
    """处理脚注、落盘成品与审计 JSON，并打印终端汇总。"""
    fn_count, fn_desc, fn_external = style_footnotes(doc, rules)
    align_footnote_numbering(doc, rules, audit)
    if fn_count:
        audit.add(-2, "footnote", "脚注正文套版",
                  note=f"{fn_count} 条脚注改为 {fn_desc}",
                  rule="typography.footnote")
    if fn_external:
        audit.add(
            -2, "footnote", "外部脚注关系未处理",
            note=f"{fn_external} 条外部脚注关系未处理（TargetMode=External"
                 f" 的外部超链接式脚注没有可解析部件，套版与体检都够不着，"
                 f"已原样保留）",
            changed=False,
        )

    doc.save(str(out))
    sanitize_docx(out)

    audit_path = out.with_suffix(".audit.json")
    audit_path.write_text(
        json.dumps(
            {
                "source": ir["source"],
                "target": rules["journal"]["name_zh"],
                "items": audit.items,
                "assumptions": rules.get("assumptions") or [],
                "assumption_sections": assume_groups.section_map(
                    rules.get("assumptions"),
                    (rules.get("verification") or {}).get("extraction"),
                ),
                "rejected": sorted(rejects),
                "checked_blocks": audit.blocks_seen,
                "changed_blocks": len({
                    it["idx"] for it in audit.items
                    if it.get("changed", True)
                    and not it.get("rejected")
                    and not str(it["idx"]).startswith("-")
                }),
                "fields": ir.get("fields") or {},
            },
            ensure_ascii=False, indent=2,
        ),
        encoding="utf-8",
    )

    print(f"已生成: {out}")
    print(f"审计条目: {len(audit.items)} 条 → {audit_path.name}")
    if rejects:
        print(f"已驳回: {len(rejects)} 条改动（保留原文）")
    kinds = {}
    for it in audit.items:
        kinds[it["action"]] = kinds.get(it["action"], 0) + 1
    for k, v in sorted(kinds.items(), key=lambda x: -x[1]):
        print(f"   {v:4d}  {k}")
    if ir.get("unsupported_content_blocks"):
        print(f"未处理内容块: {ir['unsupported_content_blocks']} 个"
              f"（内容控件里未识别的块级节点、取空或嵌套超过 "
              f"{SDT_MAX_DEPTH} 层的内容控件，已原样保留）")
    if fn_external:
        print(f"{fn_external} 条外部脚注关系未处理"
              f"（外部超链接式脚注没有可解析部件，已原样保留）")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ir")
    ap.add_argument("ruleset")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--reject", help="驳回清单 JSON：{\"ids\": [...]} 或 [...]，键为「块序号|动作」")
    ap.add_argument("--citation", action="store_true",
                    help="编号引用改为目标刊的作者-年份体例（会改写文献条目文字，默认不做）")
    a = ap.parse_args()

    ir = json.loads(Path(a.ir).read_text(encoding="utf-8"))
    rules = json.loads(Path(a.ruleset).read_text(encoding="utf-8"))
    _validate_ruleset_or_exit(rules, a.ruleset)

    src_docx = Path(a.ir.replace(".ir.json", ".docx"))
    doc = Document(str(src_docx))

    rejects = set()
    if a.reject and Path(a.reject).is_file():
        raw = json.loads(Path(a.reject).read_text(encoding="utf-8"))
        rejects = set(raw.get("ids", []) if isinstance(raw, dict) else raw)

    audit = Audit(rejects)
    ctx = _RenderCtx(doc, ir, rules, audit)

    _apply_page_setup(doc, rules, audit)
    elems = _index_body_elements(doc)

    for blk in ir["blocks"]:
        el = elem_of(blk, elems)
        if el is None:
            continue
        audit.blocks_seen += 1
        if blk.get("sdt_pos") is not None:
            blk = {**blk, "idx": f'{blk["idx"]}.{blk["sdt_pos"]}'}
        _render_block(ctx, audit, blk, el)

    reorder_notes(elems, ir, rules, audit)
    if a.citation:
        apply_citation(doc, elems, ir, rules, audit)

    _finalize_and_write_outputs(doc, ir, rules, audit, rejects, Path(a.out))


if __name__ == "__main__":
    main()
