"""期刊规则集加载、拼音排序与签名失效缓存。

从 app.py 拆出，使规则库元信息读取与缓存管理独立成层；所有目录与覆盖点
均通过 app_mod 动态解析，确保测试 monkeypatch（如 RULES_DIR / _load_journals_uncached）生效。
"""

from __future__ import annotations

import copy
import json
import re
import sys
import threading

try:                                  # 有 pypinyin 就按真实拼音排（多音字也对，如「会计」= kuai）
    from pypinyin import lazy_pinyin as _lazy_pinyin
except Exception:                     # 没有就退回 GB2312 近似序，不让功能因此挂掉
    _lazy_pinyin = None

_JOURNALS_CACHE = {"key": None, "items": []}
_JOURNALS_CACHE_LOCK = threading.Lock()
_RULES_CACHE = {}
_RULES_CACHE_LOCK = threading.Lock()


def rules_of(app_mod, jid):
    if not app_mod.JID_RE.match(jid or ""):      # 不合法的 id 不参与路径拼接（同 draft_dir）
        return None
    p = app_mod.RULES_DIR / f"{jid}.json"
    cache_key = (str(app_mod.RULES_DIR), jid)
    try:
        st = p.stat()
    except OSError:
        with _RULES_CACHE_LOCK:
            _RULES_CACHE.pop(cache_key, None)
        return None
    stamp = (st.st_mtime_ns, st.st_size)
    with _RULES_CACHE_LOCK:
        cached = _RULES_CACHE.get(cache_key)
        if cached is not None and cached[0] == stamp:
            return copy.deepcopy(cached[1])
    # 坏 JSON（硬杀留下的截断 / 手改坏）只让这本刊不可用，与列表侧
    # _load_journals_uncached「坏文件只跳过」同一口径，别把整页拖成 500。
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):        # 与 read_json_safe 同款异常集
        with _RULES_CACHE_LOCK:
            _RULES_CACHE.pop(cache_key, None)
        return None
    with _RULES_CACHE_LOCK:
        _RULES_CACHE[cache_key] = (stamp, data)
    return copy.deepcopy(data)


def pinyin_key(app_mod, text):
    if _lazy_pinyin is not None:
        # 用空格连接各个音节：这样「jin rong」排在「jing ji」前面，
        # 直接拼字符串会把 jing 的 g 拿去和 r 比较，把「经济」排到「金融」前面
        return " ".join(_lazy_pinyin(text)).lower()
    return app_mod._gb_sort_key(text)


def load_journals_uncached(app_mod):
    """读取全部期刊规则集。单本字段缺失只让这本刊消失，不让整站 500。"""
    items = []
    qv = app_mod.query_view
    for f in sorted(app_mod.RULES_DIR.glob("*.json")):
        try:
            d = json.loads(f.read_text(encoding="utf-8"))
            body = d["typography"]["body"]
            ls = body.get("line_spacing", {}) or {}
            line_label = qv._fmt_line(ls) or ""
            v = d.get("verification", {})
            cc = v.get("cross_check", {})
            auth = v.get("typography_authority") or "published"
            lang = d["journal"].get("language")
            if lang not in ("zh", "en"):
                lang = (
                    "zh"
                    if re.search(r"[\u4e00-\u9fff]", d["journal"]["name_zh"])
                    else "en"
                )
            en_name = d["journal"].get("name_en", "")
            # 英文刊的 name_zh 往往就是英文名的截断版，标题一律用完整英文名
            display = (
                en_name or d["journal"]["name_zh"]
                if lang == "en"
                else d["journal"]["name_zh"]
            )
            items.append({
                "id": d["journal"]["id"],
                "lang": lang,
                "name": display,
                "en": en_name,
                "body": f'{body["font_cn"]} {body["size_pt"]:g}pt',
                "line": body.get("line_spacing", {}).get("value_pt"),
                "line_label": line_label,
                "levels": len(d["headings"]["levels"]),
                "cite": (
                    "编号制" if d["citation"]["system"] == "numbered" else "作者年制"
                ),
                "note_order": qv._fmt_note_layers(d["tables"]["note_layers"]) or "",
                "words": (d.get("limits", {}).get("total") or {}).get("value"),
                "words_label": qv._fmt_total(d.get("limits")) or "该刊不设上限",
                "abstract": app_mod._abstract_card(d.get("limits", {}).get("abstract")),
                "status": v.get("status", "unverified"),
                "status_label": app_mod.STATUS_LABEL.get(v.get("status"), "未知"),
                "authority": auth,
                "auth_label": app_mod.AUTH_LABEL.get(auth, "未声明"),
                "auth_class": app_mod.AUTH_CLASS.get(auth, "a-pub"),
                "samples": cc.get("samples"),
                "spec": (app_mod.RULES_DIR / f'{d["journal"]["id"]}.spec.html').exists(),
            })
        except Exception as e:  # noqa: BLE001
            print(f"[warn] 跳过规则集 {f.name}：{e}", file=sys.stderr)
            continue

    # 中文按拼音、英文按字母，各自升序；两组分开排，避免混在一起
    items.sort(
        key=lambda j: (
            (0, app_mod._pinyin_key(j["name"]))
            if j["lang"] == "zh"
            else (1, j["name"].lower())
        )
    )
    return items


def journals_signature(app_mod):
    """规则 JSON、规格页的存在性与 mtime/size：任一变化即让列表缓存失效。"""
    parts = []
    for f in sorted(app_mod.RULES_DIR.glob("*.json")):
        st = f.stat()
        spec = f.with_suffix(".spec.html")
        spec_st = spec.stat() if spec.exists() else None
        parts.append((
            f.name,
            st.st_mtime_ns,
            st.st_size,
            bool(spec_st),
            spec_st.st_mtime_ns if spec_st else 0,
            spec_st.st_size if spec_st else 0,
        ))
    return (str(app_mod.RULES_DIR), tuple(parts))


def load_journals(app_mod):
    """带签名校验的期刊列表缓存。

    页面一次渲染会多次要列表（工作台、导航、换刊下拉）。每次重解析二十多份
    规则 JSON 没有意义；规则发布或规格页重建会改变签名，下一次请求自动刷新。
    返回浅拷贝，调用方 append/改列表不会污染缓存。
    """
    try:
        key = app_mod._journals_signature()
    except OSError:
        return app_mod._load_journals_uncached()   # 文件正被替换时退回无缓存读取
    with _JOURNALS_CACHE_LOCK:
        if _JOURNALS_CACHE["key"] != key:
            _JOURNALS_CACHE["items"] = app_mod._load_journals_uncached()
            _JOURNALS_CACHE["key"] = key
        return [dict(j) for j in _JOURNALS_CACHE["items"]]


def journal_groups(app_mod, items=None):
    items = items if items is not None else app_mod.load_journals()
    zh = [j for j in items if j["lang"] == "zh"]
    en = [j for j in items if j["lang"] != "zh"]
    groups = []
    if zh:
        groups.append({"key": "zh", "title": "中文期刊", "list": zh})
    if en:
        groups.append({"key": "en", "title": "英文期刊", "list": en})
    return groups


def journal_by_id(app_mod, jid):
    for j in app_mod.load_journals():
        if j["id"] == jid:
            return j
    return None
