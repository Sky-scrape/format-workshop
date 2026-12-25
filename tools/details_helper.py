"""补录页字段定义、缺件判定与换刊承接辅助逻辑。

集中管理前后端共享的补录字段清单、placement 展示分组与作者信息承接计算，
保持 app.py 路由精简且逻辑单一真源。
"""

import re

import author_profile
from fields_registry import (
    DETAIL_FIELDS,
    FOOTER_FIELDS_UI as FOOTER_FIELDS,
    MISSING_TO_FIELD,
)
from jobstore import read_json, read_json_safe

# 补录字段与驳回列表服务端硬闸
DETAIL_FIELD_MAX = 20000
REJECT_IDS_MAX = 2000

BLOCK_LABEL = {"author_note": "作者简介"}

PLACEMENT_GROUPS = (
    ("author_page", "作者信息页", "单独成页放在正文之前，匿名稿整页删除"),
    ("byline", "署名行", "写在标题下方的作者与单位行"),
    ("footnote", "首页脚注", "写在首页底部，不占正文篇幅"),
    ("before_references", "参考文献之前", "放在正文末尾、参考文献之前"),
    ("back_matter", "文末", "排在参考文献之后"),
    ("separate_file", "另附文件", "单独成文件随稿提交，不写进正文"),
    ("submission_system", "投稿系统", "在投稿系统表单里逐项填写，不写进稿件"),
    ("title_page", "独立标题页", "只出现在独立标题页，正文稿不含"),
)
PLACEMENT_ALIASES = {"system": "submission_system"}
_PLACEMENT_KEYS = {key for key, *_ in PLACEMENT_GROUPS}


def anonymized_types(rules):
    """该刊要求匿名时必须从正文删掉的块类型。"""
    submission = (rules or {}).get("submission") or {}
    if not submission.get("anonymous"):
        return set()
    return {t for t in (submission.get("anonymize_blocks") or []) if isinstance(t, str)}


def blocking_details(rows_raw, data, rules=None, *, compliance_mod=None):
    """会阻断排版的必备要件，带补录页锚点。"""
    cr = compliance_mod
    non_actionable = getattr(cr, "NON_ACTIONABLE", set())
    external_blocks = getattr(cr, "EXTERNAL_BLOCKS", set())
    anonymized = anonymized_types(rules)
    out, seen = [], set()
    for t, lang, name, ok, req in rows_raw or []:
        if ok or not req:
            continue
        if t in non_actionable or t in external_blocks or t in anonymized:
            continue
        key = MISSING_TO_FIELD.get((t, lang))
        if key and (data.get(key) or "").strip():
            continue
        label = BLOCK_LABEL.get(t, name)
        if label in seen:
            continue
        seen.add(label)
        out.append({"label": label, "anchor": key or "", "block": t})
    return out


def blocking_missing(rows_raw, data, rules=None, *, compliance_mod=None):
    return [x["label"] for x in blocking_details(rows_raw, data, rules, compliance_mod=compliance_mod)]


def optional_missing(rows_raw, *, compliance_mod=None):
    non_actionable = getattr(compliance_mod, "NON_ACTIONABLE", set())
    external_blocks = getattr(compliance_mod, "EXTERNAL_BLOCKS", set())
    return [
        name for t, _lang, name, ok, req in rows_raw or []
        if not ok and not req and t not in non_actionable and t not in external_blocks
    ]


def author_page_enabled(rules):
    ap = ((rules or {}).get("submission") or {}).get("author_page") or {}
    return bool(ap.get("separate_page"))


def footnote_fields(rules):
    out = {}
    for f in (rules or {}).get("personal_fields") or []:
        if isinstance(f, dict) and f.get("id") and f.get("placement") == "footnote":
            out[f["id"]] = f.get("label_zh") or f["id"]
    return out


def author_info_handoff(old, new, saved=None):
    """换刊时人员信息的承接提醒（DESIGN §13.3）。"""
    if not old or not new:
        return []
    old_name = (old.get("journal") or {}).get("name_zh") or "原刊"
    new_name = (new.get("journal") or {}).get("name_zh") or "目标刊"
    notes = []
    old_ap, new_ap = author_page_enabled(old), author_page_enabled(new)
    if old_ap and not new_ap:
        labels = [
            f.get("label_zh") or f.get("id")
            for f in old.get("personal_fields") or []
            if isinstance(f, dict) and f.get("placement") == "author_page"
        ]
        filled = [
            f["id"] for f in old.get("personal_fields") or []
            if isinstance(f, dict) and f.get("placement") == "author_page"
            and (saved or {}).get(f.get("id") or "")
        ]
        detail = (
            "已填的 " + "、".join(
                f.get("label_zh") or f["id"] for f in old.get("personal_fields") or []
                if isinstance(f, dict) and f["id"] in filled
            )
            if filled
            else ("、".join(labels[:4]) + ("等" if len(labels) > 4 else "") if labels else "作者信息页")
        )
        notes.append(
            f"《{old_name}》要求作者信息单独成页；《{new_name}》不设作者页。"
            f"原作者页上的 {detail} 不会自动写进新成品——"
            f"这些信息只会出现在首页脚注与署名行，请在下方补录页确认通讯作者与基金信息。"
        )
    elif not old_ap and new_ap:
        notes.append(
            f"《{new_name}》要求作者信息单独成页，下方补录页已列出需要填写的字段；"
            f"匿名稿会整页删除，署名稿保留。"
        )
    old_fn, new_fn = footnote_fields(old), footnote_fields(new)
    lost = [label for fid, label in old_fn.items() if fid not in new_fn]
    if lost:
        notes.append(
            f"原刊写在首页脚注的 {'、'.join(lost[:4])} 在《{new_name}》规则集里没有对应字段，"
            f"不会自动带过去；如需保留，请在补录页的「首页脚注」里手工填写。"
        )
    return notes


def author_page_handoff_text(old, saved=None):
    """把原作者页上已填的身份字段拼成可编辑的首页脚注草稿。"""
    if not old:
        return ""
    keep = {
        "author_name", "affiliation", "organization_and_position",
        "professional_title", "highest_degree", "research_direction",
        "corresponding_author", "email", "phone", "mailing_address",
        "author_bio",
    }
    parts = []
    for f in old.get("personal_fields") or []:
        if not isinstance(f, dict) or f.get("placement") != "author_page":
            continue
        fid = f.get("id") or ""
        val = str((saved or {}).get(fid) or "").strip()
        if fid not in keep or not val:
            continue
        parts.append(f"{f.get('label_zh') or fid}：{val}")
    return "；".join(parts)[:1000]


def author_page_fields(rules, saved=None):
    """该刊要求作者信息单独成页时，列出这一页还需要作者填的项。"""
    ap = (rules.get("submission") or {}).get("author_page") or {}
    if not ap.get("separate_page"):
        return []
    known = {k for k, *_ in DETAIL_FIELDS} | {k for k, *_ in FOOTER_FIELDS}
    known |= {
        "paper_title", "author_name", "authors", "abstract", "keywords",
        "paper_title_en", "funding_info", "funding",
    }
    wanted = set(ap.get("fields") or [])
    saved = saved or {}
    out = []
    for f in rules.get("personal_fields") or []:
        fid = f.get("id")
        if fid in known or (wanted and fid not in wanted):
            continue
        out.append({
            "key": fid,
            "label": f.get("label_zh") or fid,
            "hint": f.get("hint") or "",
            "value": saved.get(fid, ""),
        })
    return out


def placement_groups(rules):
    """把 personal_fields 按 placement 分组交给模板。"""
    buckets = {}
    for f in rules.get("personal_fields") or []:
        if not isinstance(f, dict) or not f.get("id"):
            continue
        key = (f.get("placement") or "").strip()
        key = PLACEMENT_ALIASES.get(key, key)
        if key not in _PLACEMENT_KEYS:
            key = "other"
        buckets.setdefault(key, []).append({
            "id": f["id"],
            "label": f.get("label_zh") or f["id"],
            "required": bool(f.get("required")),
            "note": f.get("note") or "",
            "prefill": bool(f.get("prefill_from_paper")),
        })
    groups = [
        {"key": key, "title": title, "desc": desc, "items": buckets[key]}
        for key, title, desc in PLACEMENT_GROUPS
        if buckets.get(key)
    ]
    if buckets.get("other"):
        groups.append({
            "key": "other",
            "title": "其他位置",
            "desc": "规则集未登记放置位置，请按编辑部要求处理",
            "items": buckets["other"],
        })
    return groups


def preflight_summary(raw):
    """详情页用的体检摘要。坏文件/未生成返回 None。"""
    if not isinstance(raw, dict):
        return None
    if raw.get("error"):
        return {"error": str(raw["error"])[:400]}
    st = raw.get("stats") or {}
    cov = raw.get("coverage") or {}
    return {
        "auto": st.get("auto", 0),
        "manual": st.get("manual", 0),
        "ok": st.get("ok", 0),
        "inherited": st.get("inherited", 0),
        "unchecked": st.get("unchecked", 0),
        "coverage": cov.get("text", ""),
    }


META_OVERRIDE_KEYS = ("meta_title", "meta_authors", "meta_keywords")


def collect_details_form(form, rules):
    """从补录表单提取待保存字段（含已识别元数据的轻量纠偏），并检出超长字段。"""
    data = {}
    for key, *_ in DETAIL_FIELDS:
        data[key] = (form.get(key) or "").strip()
    for key, *_ in FOOTER_FIELDS:
        data[key] = (form.get(key) or "").strip()
    for f in author_page_fields(rules):
        data[f["key"]] = (form.get(f["key"]) or "").strip()
    for key in META_OVERRIDE_KEYS:
        val = (form.get(key) or "").strip()
        if val:
            data[key] = val
    oversized = [k for k, v in data.items() if len(v) > DETAIL_FIELD_MAX]
    return data, oversized


def build_details_context(d, meta, *, rules, rows_raw, compliance_mod):
    """构建 details.html 模板上下文。"""
    jid = meta.get("journal", "")
    saved = read_json(d / "details.json", {}) or {}
    ir = read_json(d / "manuscript.ir.json", {}) or {}

    missing_keys = []
    for t, lang, _name, ok, req in rows_raw:
        if ok or not req:
            continue
        key = MISSING_TO_FIELD.get((t, lang))
        if key:
            missing_keys.append(key)

    blocks = [b for b in (ir.get("blocks") or []) if isinstance(b, dict) and b.get("type")]
    present = {
        (b["type"], "en" if b["type"].startswith("english_") or b.get("lang") == "en" else "zh")
        for b in blocks
    }
    field_rows = []
    for key, btype, lang, label, hint in DETAIL_FIELDS:
        need = key in missing_keys
        has = (btype, lang) in present
        if need or has or key == "affiliation_zh":
            field_rows.append({"key": key, "label": label, "hint": hint, "need": need, "value": ""})

    fm = [b.get("text", "") for b in blocks if b["type"] == "front_matter"]
    authors = fm[-1] if fm else ""
    stats = ir.get("stats") or {}
    keys = [re.sub(r"^关键词\s*[:：]\s*", "", b.get("text", "")) for b in blocks if b["type"] == "keywords"]
    abstract = [b.get("text", "") for b in blocks if b["type"] == "abstract"]

    import state_db
    mkey, mtitle = state_db.manuscript_key(ir, meta.get("original", ""))
    mem_profile = state_db.load_manuscript_profile(d.parent, mkey) if mkey else None
    mem_details = (mem_profile or {}).get("details") or {}
    memory_prefilled = 0

    for f in field_rows:
        val = saved.get(f["key"], "")
        if not val and mem_details.get(f["key"]):
            val = mem_details[f["key"]]
            memory_prefilled += 1
        f["value"] = val

    profile_vals, _profile_saved_n = author_profile.prefill(saved)
    profile_prefilled = 0
    for f in field_rows:
        if not f["value"] and profile_vals.get(f["key"]):
            f["value"] = profile_vals[f["key"]]
            profile_prefilled += 1
    footer_values = []
    for k, label, hint in FOOTER_FIELDS:
        value = saved.get(k, "")
        if not value and mem_details.get(k):
            value = mem_details[k]
            memory_prefilled += 1
        elif not value and profile_vals.get(k):
            value = profile_vals[k]
            profile_prefilled += 1
        footer_values.append((k, label, hint, value))
    author_values = author_page_fields(rules, saved)
    for f in author_values:
        if not f["value"] and mem_details.get(f["key"]):
            f["value"] = mem_details[f["key"]]
            memory_prefilled += 1
        elif not f["value"] and profile_vals.get(f["key"]):
            f["value"] = profile_vals[f["key"]]
            profile_prefilled += 1

    cite_cfg = rules.get("citation") or {}
    cite_rl = cite_cfg.get("reference_list") or {}
    has_cite = any("[" in (b.get("text") or "") and "]" in (b.get("text") or "") for b in blocks if b["type"] == "body")
    cite_label = {"author-year": "作者-年份制（张三，2020）", "numbered": "顺序编码制（[1]）"}.get(
        cite_cfg.get("system"), ""
    )
    citation_offered = (
        cite_cfg.get("system") == "author-year" and bool(cite_rl.get("templates")) and has_cite
    )
    blocking_items = blocking_details(rows_raw, saved, rules, compliance_mod=compliance_mod)
    blocking_anchors = {x["anchor"] for x in blocking_items if x["anchor"]}
    return {
        "rules": rules,
        "citation_offered": citation_offered,
        "citation_label": cite_label,
        "citation_on": bool(meta.get("citation")),
        "journal": meta.get("journal_name", jid),
        "title": saved.get("meta_title") or (fm[0] if fm else ""),
        "authors": saved.get("meta_authors") or authors,
        "abstract_len": len(re.sub(r"\s", "", abstract[0])) if abstract else 0,
        "keywords": saved.get("meta_keywords") or (keys[0] if keys else ""),
        "meta_overridden": any(saved.get(k) for k in META_OVERRIDE_KEYS),
        "fields": field_rows,
        "footer_fields": footer_values,
        "author_fields": author_values,
        "profile_enabled": author_profile.load()["enabled"],
        "profile_prefilled": profile_prefilled,
        "memory_prefilled": memory_prefilled,
        "memory_restored_blocks": int(ir.get("memory_restored_count") or 0),
        "memory_title": (mem_profile or {}).get("title") or mtitle,
        "placement_groups": placement_groups(rules),
        "blocking": [x["label"] for x in blocking_items],
        "blocking_items": blocking_items,
        "blocking_anchors": blocking_anchors,
        "submit_blocked": False,
        "optional_missing": optional_missing(rows_raw, compliance_mod=compliance_mod),
        "preflight": preflight_summary(read_json_safe(d / "preflight.json")),
        "has_preflight": (d / "preflight.html").is_file(),
        "stats": stats,
        "saved": saved,
    }
