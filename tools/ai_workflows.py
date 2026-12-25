"""AI 深度工作流模块：严格遵守「正文零改写」底线的 5 项高价值能力。

1. parse_references_ai + cross_check_citations：参考文献结构化解析与正文引用漏引/多引交叉核验；
2. audit_anonymity_semantic：语义级隐性匿名泄露审查（只读清单，绝不自动改字）；
3. generate_detail_draft：补录页显式点击触发的英文标题/摘要/关键词/投稿信草稿（只填输入框）；
4. inspect_preview_visual：多模态视觉模型（VLM）首页排版截图质检；
5. ask_submission_advisor：强绑定本机真实体检数据与目标刊规则集的投稿顾问问答。
"""

from __future__ import annotations

import base64
import json
import re
from pathlib import Path

import ai_assist

_JSON_BLOCK_RE = re.compile(r"\{.*\}", re.DOTALL)
_NUM_CITE_RE = re.compile(r"\[(\d+(?:\s*[-–—,，]\s*\d+)*)\]")
_YEAR_RE = re.compile(r"(?:19|20)\d{2}[a-z]?")


def _extract_json_obj(text: str) -> dict:
    if not text:
        return {}
    s = text.strip()
    if s.startswith("```"):
        parts = s.split("```")
        s = parts[1] if len(parts) > 1 else s.lstrip("`")
        if "\n" in s:
            s = s.split("\n", 1)[1]
    lo, hi = s.find("{"), s.rfind("}")
    if lo < 0 or hi <= lo:
        return {}
    try:
        obj = json.loads(s[lo:hi + 1])
        return obj if isinstance(obj, dict) else {}
    except json.JSONDecodeError:
        return {}


def _prepare_cfg(cfg=None) -> dict:
    return {**ai_assist.DEFAULTS, **(cfg or ai_assist.load_config())}


def _redact_if_cloud(text: str, cfg: dict) -> tuple[str, dict]:
    if cfg.get("privacy_redact", True) and not ai_assist.is_local_endpoint(cfg.get("base_url")):
        return ai_assist.redact_pii(text)
    return text, {}


# ---------------------------------------------------------------- 1. 参考文献结构化与交叉核验
def parse_references_ai(ref_items: list[dict], cfg=None, *, cache_dir=None) -> list[dict]:
    """将非标中英文参考文献条目解析为结构化字段 JSON，绝不修改原稿文本。"""
    cfg = _prepare_cfg(cfg)
    if not ref_items or not ai_assist.available(cfg):
        return []
    sample = [{"idx": it.get("idx", i), "text": str(it.get("text") or "")[:360]} for i, it in enumerate(ref_items[:80])]
    prompt = (
        "你是学术参考文献结构化解析器。请将每条参考文献拆解为标准字段，绝不编造不存在的信息，缺项留空字符串。\n"
        '严格输出 JSON：{"refs":[{"idx":1,"authors":["张三"],"year":"2023","title":"...","journal":"...",'
        '"volume":"","issue":"","pages":"","ref_type":"J","doi":""}]}'
    )
    user_payload = json.dumps({"refs": sample}, ensure_ascii=False)
    redacted, mapping = _redact_if_cloud(user_payload, cfg)
    raw = ai_assist._chat(
        cfg,
        [{"role": "system", "content": prompt}, {"role": "user", "content": redacted}],
        max_tokens=4096,
        json_mode=True,
        task="fast",
        cache_dir=cache_dir,
    )
    restored = ai_assist.restore_pii(raw, mapping)
    obj = _extract_json_obj(restored)
    rows = obj.get("refs") if isinstance(obj.get("refs"), list) else []
    out = []
    for r in rows:
        if not isinstance(r, dict):
            continue
        out.append({
            "idx": r.get("idx"),
            "authors": r.get("authors") if isinstance(r.get("authors"), list) else [],
            "year": str(r.get("year") or "").strip(),
            "title": str(r.get("title") or "").strip(),
            "journal": str(r.get("journal") or "").strip(),
            "volume": str(r.get("volume") or "").strip(),
            "issue": str(r.get("issue") or "").strip(),
            "pages": str(r.get("pages") or "").strip(),
            "ref_type": str(r.get("ref_type") or "").strip(),
            "doi": str(r.get("doi") or "").strip(),
        })
    return out


def cross_check_citations(ir: dict, parsed_refs: list[dict]) -> dict:
    """确定性交叉核验：对比正文引文与结构化参考文献，检出缺失字段、疑似未引或断号。"""
    blocks = (ir or {}).get("blocks") or []
    body_text = "\n".join(str(b.get("text") or "") for b in blocks if isinstance(b, dict) and b.get("type") == "body")

    cited_nums: set[int] = set()
    for m in _NUM_CITE_RE.finditer(body_text):
        for seg in re.split(r"[,，]", m.group(1)):
            seg = seg.strip()
            if "-" in seg or "–" in seg or "—" in seg:
                parts = re.split(r"[-–—]", seg)
                if len(parts) == 2 and parts[0].strip().isdigit() and parts[1].strip().isdigit():
                    lo, hi = int(parts[0].strip()), int(parts[1].strip())
                    if 1 <= lo <= hi <= 500:
                        cited_nums.update(range(lo, hi + 1))
            elif seg.isdigit():
                cited_nums.add(int(seg))

    incomplete = []
    uncited_guess = []
    for pos, r in enumerate(parsed_refs, 1):
        missing = []
        if not r.get("authors"):
            missing.append("作者")
        if not r.get("year"):
            missing.append("年份")
        if not r.get("title"):
            missing.append("题名")
        if missing:
            incomplete.append({"no": pos, "title": r.get("title") or f"第 {pos} 条", "missing": missing})
        # 顺序编码制下检查是否从未被正文引用
        if cited_nums and pos not in cited_nums:
            uncited_guess.append({"no": pos, "title": r.get("title") or f"第 {pos} 条"})
        elif not cited_nums and r.get("authors") and r.get("year"):
            first_author = str(r["authors"][0]).split()[0].strip()
            if first_author and len(first_author) >= 2 and first_author not in body_text:
                uncited_guess.append({"no": pos, "title": r.get("title") or f"第 {pos} 条", "author": first_author})

    out_of_range = sorted(n for n in cited_nums if n > len(parsed_refs)) if parsed_refs else []
    return {
        "total_refs": len(parsed_refs),
        "cited_numbers_count": len(cited_nums),
        "out_of_range_citations": out_of_range,
        "incomplete_refs": incomplete[:20],
        "uncited_refs": uncited_guess[:20],
    }


# ---------------------------------------------------------------- 2. 语义级匿名泄露深度审查
def audit_anonymity_semantic(ir: dict, cfg=None, *, cache_dir=None) -> list[dict]:
    """只读扫描正文与脚注中的隐性匿名泄露（如自引「笔者前期研究」、机构实验室提及等）。"""
    cfg = _prepare_cfg(cfg)
    if not ai_assist.available(cfg):
        return []
    blocks = (ir or {}).get("blocks") or []
    # 聚焦正文、脚注、表注与致谢中可能隐含作者身份的段落
    cands = []
    risk_hints = ("笔者", "本人", "本文作者", "课题组", "我院", "我校", "本团队", "前期研究", "基金", "资助", "感谢", "致谢", "实验室", "github.com", "http", "our previous", "we previously", "my earlier")
    for b in blocks:
        if not isinstance(b, dict):
            continue
        bt = str(b.get("type") or "")
        if bt not in ("body", "table_note", "acknowledgement", "appendix", "footnote"):
            continue
        txt = " ".join(str(b.get("text") or "").split()).strip()
        if not txt:
            continue
        low = txt.lower()
        if any(h in low for h in risk_hints) or bt == "acknowledgement":
            cands.append({"idx": b.get("idx"), "type": bt, "text": txt[:420]})
    if not cands:
        # 即使没触发关键词，也抽检前 8 段正文（引言最容易出现自引与课题组线索）
        for b in blocks:
            if isinstance(b, dict) and b.get("type") == "body":
                txt = " ".join(str(b.get("text") or "").split()).strip()
                if txt:
                    cands.append({"idx": b.get("idx"), "type": "body", "text": txt[:360]})
                if len(cands) >= 8:
                    break
    if not cands:
        return []

    prompt = (
        "你是学术期刊双盲审稿的匿名合规审查员。请仅找出可能暴露作者身份或所属机构的语义线索"
        "（例如：自引「笔者前期研究（张三，2022）」、提及「我院/我校/本课题组」、正文残留基金号/致谢/个人代码库链接）。\n"
        "严禁改写原文，只输出审查清单 JSON：\n"
        '{"findings":[{"idx":12,"snippet":"原句关键片段","leak_type":"隐性自引|机构线索|基金/致谢残留|链接泄露",'
        '"severity":"high|medium","suggestion":"简短脱敏建议"}]}'
    )
    user_payload = json.dumps({"paragraphs": cands[:35]}, ensure_ascii=False)
    redacted, mapping = _redact_if_cloud(user_payload, cfg)
    raw = ai_assist._chat(
        cfg,
        [{"role": "system", "content": prompt}, {"role": "user", "content": redacted}],
        max_tokens=3000,
        json_mode=True,
        task="reasoning",
        cache_dir=cache_dir,
    )
    restored = ai_assist.restore_pii(raw, mapping)
    obj = _extract_json_obj(restored)
    findings = obj.get("findings") if isinstance(obj.get("findings"), list) else []
    out = []
    for f in findings:
        if not isinstance(f, dict):
            continue
        out.append({
            "idx": f.get("idx"),
            "snippet": str(f.get("snippet") or "")[:160],
            "leak_type": str(f.get("leak_type") or "匿名风险")[:30],
            "severity": "high" if str(f.get("severity") or "").lower() == "high" else "medium",
            "suggestion": str(f.get("suggestion") or "")[:180],
        })
    return out


# ---------------------------------------------------------------- 3. 显式点击触发的补录草稿生成
_DRAFT_FIELD_PROMPTS = {
    "english_title": "请根据下方中文论文标题与摘要，撰写一句地道、符合国际经济学/管理学期刊规范的英文标题（Title Case，只输出英文标题本身，不要加引号或解释）。",
    "english_abstract": "请根据下方中文摘要，忠实翻译并润色为符合英文学术期刊规范的英文摘要（150-250词，保持原研究结论与数据准确，不捏造新数据，只输出英文摘要正文）。",
    "english_keywords": "请根据下方中文关键词，输出对应的规范英文关键词，用英文分号加空格（; ）分隔，只输出关键词行本身。",
    "cover_letter": "请根据下方论文标题、摘要与目标期刊，起草一封简洁专业的中文投稿信（Cover Letter，180-280字，说明研究问题、主要贡献与未一稿多投声明，留出【作者姓名】占位）。",
}


def generate_detail_draft(field_key: str, ir: dict, rules: dict, cfg=None) -> str:
    """仅在用户主动点击时生成补录草稿，只返回文本填入表单输入框，绝不直接改稿。"""
    if field_key not in _DRAFT_FIELD_PROMPTS:
        raise ValueError(f"不支持的草稿字段：{field_key}")
    cfg = _prepare_cfg(cfg)
    if not ai_assist.available(cfg):
        raise RuntimeError("尚未启用 AI 配置，请先在设置页配置模型接口。")

    blocks = (ir or {}).get("blocks") or []
    title = next((b.get("text", "") for b in blocks if isinstance(b, dict) and b.get("type") == "title"), "")
    if not title:
        title = next((b.get("text", "") for b in blocks if isinstance(b, dict) and b.get("type") == "front_matter"), "")
    abstract = next((b.get("text", "") for b in blocks if isinstance(b, dict) and b.get("type") == "abstract"), "")
    keywords = next((b.get("text", "") for b in blocks if isinstance(b, dict) and b.get("type") == "keywords"), "")
    jname = ((rules or {}).get("journal") or {}).get("name_zh") or "目标期刊"

    ctx = f"目标期刊：{jname}\n中文标题：{title[:200]}\n中文摘要：{abstract[:1200]}\n中文关键词：{keywords[:200]}"
    redacted, mapping = _redact_if_cloud(ctx, cfg)
    raw = ai_assist._chat(
        cfg,
        [
            {"role": "system", "content": _DRAFT_FIELD_PROMPTS[field_key]},
            {"role": "user", "content": redacted},
        ],
        max_tokens=1200,
        json_mode=False,
        task="reasoning",
    )
    return ai_assist.restore_pii((raw or "").strip(), mapping)


# ---------------------------------------------------------------- 4. 多模态 VLM 首页版式巡检
def inspect_preview_visual(image_paths: list[Path | str], journal_name: str, cfg=None) -> dict:
    """将本机渲染出的成品前两页 PNG 发送给视觉模型做编辑部视角排版质检。"""
    cfg = _prepare_cfg(cfg)
    if not ai_assist.available(cfg):
        raise RuntimeError("尚未启用 AI 配置，请先在设置页配置支持视觉的模型。")
    valid = [Path(p) for p in image_paths if Path(p).is_file()][:2]
    if not valid:
        raise RuntimeError("尚未生成排版预览图，请先点击「生成首页排版预览」。")

    content_parts: list[dict] = [
        {
            "type": "text",
            "text": (
                f"你是《{journal_name}》的排版校对编辑。请检查以下成品稿件前 {len(valid)} 页的排版截图，"
                "重点关注：页边距对称性、标题层级与孤行寡字、表格/图题是否溢出或断页、中英文混排间距、页眉页脚规范。\n"
                '严格输出 JSON：{"score":88,"summary":"一句话总体评价","issues":[{"page":1,"area":"标题/正文/表格/页边距","severity":"high|medium|low","detail":"具体观察与修改建议"}]}'
            ),
        }
    ]
    for img_p in valid:
        b64 = base64.b64encode(img_p.read_bytes()).decode("ascii")
        content_parts.append({
            "type": "image_url",
            "image_url": {"url": f"data:image/png;base64,{b64}"},
        })

    raw = ai_assist._chat(
        cfg,
        [{"role": "user", "content": content_parts}],
        max_tokens=1800,
        json_mode=True,
        task="vision",
    )
    obj = _extract_json_obj(raw)
    return {
        "score": obj.get("score"),
        "summary": str(obj.get("summary") or "已完成版式视觉巡检。")[:240],
        "issues": [
            {
                "page": it.get("page", 1),
                "area": str(it.get("area") or "版式")[:30],
                "severity": str(it.get("severity") or "medium").lower(),
                "detail": str(it.get("detail") or "")[:240],
            }
            for it in (obj.get("issues") or [])
            if isinstance(it, dict)
        ][:8],
    }


# ---------------------------------------------------------------- 5. 强绑定上下文的投稿顾问
def ask_submission_advisor(
    question: str,
    *,
    ir: dict | None,
    rules: dict | None,
    meta: dict | None = None,
    preflight: dict | None = None,
    cfg=None,
) -> str:
    """结合本机真实 IR 统计、目标刊规则集与体检摘要回答作者的投稿与修改问题。"""
    q = (question or "").strip()
    if not q:
        raise ValueError("请输入你想咨询的问题。")
    cfg = _prepare_cfg(cfg)
    if not ai_assist.available(cfg):
        raise RuntimeError("尚未启用 AI 配置，请先在设置页配置模型接口。")

    j = (rules or {}).get("journal") or {}
    limits = (rules or {}).get("limits") or {}
    sub = (rules or {}).get("submission") or {}
    cite = (rules or {}).get("citation") or {}
    stats = (ir or {}).get("stats") or {}

    context_obj = {
        "journal": j.get("name_zh") or j.get("id") or "未知期刊",
        "language": j.get("language") or "zh",
        "limits": limits,
        "anonymous_required": bool(sub.get("anonymous")),
        "citation_system": cite.get("system"),
        "manuscript_stats": stats,
        "audit_total": (meta or {}).get("audit_total"),
        "preflight_stats": (preflight or {}).get("stats") if isinstance(preflight, dict) else None,
    }
    sys_p = (
        "你是格式工坊内置的学术投稿与版式合规顾问。你的回答必须严格基于下方提供的本机真实稿件统计与目标刊规则集，"
        "不得编造规则集里未出现的期刊要求，不得建议替作者捏造数据或学术内容。回答力求简明、分点、可直接执行（控制在 350 字以内）。"
    )
    user_p = f"当前任务实测上下文：\n{json.dumps(context_obj, ensure_ascii=False)}\n\n作者提问：{q[:600]}"
    redacted, mapping = _redact_if_cloud(user_p, cfg)
    raw = ai_assist._chat(
        cfg,
        [{"role": "system", "content": sys_p}, {"role": "user", "content": redacted}],
        max_tokens=1200,
        json_mode=False,
        task="reasoning",
    )
    return ai_assist.restore_pii((raw or "").strip(), mapping)
