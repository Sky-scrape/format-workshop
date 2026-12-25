"""SQLite 任务索引与审稿返修记忆（Manuscript Profile）存储模块。

位于 <WORK>/atelier.db（自动跟随 app.WORK，支持测试隔离），使用 Python 标准库 sqlite3：
1. jobs 表：为历史记录页提供按稿件/期刊/状态的快速检索与筛选，与磁盘目录双向同步；
2. manuscript_profiles 表（审稿返修记忆）：按论文标题或去版本号后的文件名指纹，自动记住
   同一篇论文上次填写的补录字段（英文摘要/关键词/基金/作者简介/通讯作者等）以及手工修正过
   的 IR 结构块类型（按段落文本哈希匹配），二稿/三稿返修或改投他刊时免去重复录入。
"""

from __future__ import annotations

import hashlib
import json
import re
import sqlite3
import threading
import time
from collections import Counter
from copy import deepcopy
from pathlib import Path

import ir_editor

DB_FILENAME = "atelier.db"
_INIT_LOCK = threading.Lock()
_INITIALIZED_DBS: set[tuple[str, int, int]] = set()

# 常见稿件返修/版本后缀，用于在缺少标题时将「论文_v2_修改稿.docx」归并到同一指纹
_REV_SUFFIX_RE = re.compile(
    r"(?:[\s_\-—（(\[]*(?:"
    r"v\d+(?:\.\d+)?|"
    r"ver\d+|"
    r"r\d+|"
    r"rev\d*|"
    r"final\d*|"
    r"draft\d*|"
    r"revised|"
    r"初稿|二稿|三稿|四稿|终稿|定稿|修改稿\d*|返修稿\d*|修订稿\d*|匿名稿|署名稿|盲审稿|外审稿|清样|最终版\d*|最新\d*|"
    r"20\d{6}|20\d{2}[-_.]\d{1,2}[-_.]\d{1,2}|"
    r"\(\d+\)|（\d+）"
    r")[\s_\-—）)\]]*)+$",
    re.IGNORECASE,
)
_PUNCT_WS_RE = re.compile(r"[\s\u3000·•.,，。;；:：!！?？\"'“”‘’()（）\[\]【】《》<>_\-—]+")


def _db_path(work_dir: Path | str) -> Path:
    return Path(work_dir) / DB_FILENAME


def _connect(work_dir: Path | str) -> sqlite3.Connection:
    p = _db_path(work_dir)
    p.parent.mkdir(parents=True, exist_ok=True)
    existed_before = p.is_file() and p.stat().st_size > 0
    conn = sqlite3.connect(str(p), timeout=5.0)
    conn.row_factory = sqlite3.Row
    need_init = not existed_before
    key = None
    if not need_init:
        try:
            st = p.stat()
            key = (str(p.resolve()), st.st_dev, st.st_ino)
            with _INIT_LOCK:
                need_init = key not in _INITIALIZED_DBS
        except OSError:
            need_init = True
    if need_init:
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS jobs (
                job_id TEXT PRIMARY KEY,
                original TEXT NOT NULL DEFAULT '',
                journal TEXT NOT NULL DEFAULT '',
                journal_name TEXT NOT NULL DEFAULT '',
                stage TEXT NOT NULL DEFAULT '',
                pinned INTEGER NOT NULL DEFAULT 0,
                failed INTEGER NOT NULL DEFAULT 0,
                parse_failed INTEGER NOT NULL DEFAULT 0,
                has_anon INTEGER NOT NULL DEFAULT 0,
                audit_total INTEGER,
                created TEXT NOT NULL DEFAULT '',
                mtime REAL NOT NULL DEFAULT 0,
                mkey TEXT NOT NULL DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS idx_jobs_pinned_mtime ON jobs(pinned DESC, mtime DESC);

            CREATE TABLE IF NOT EXISTS manuscript_profiles (
                mkey TEXT PRIMARY KEY,
                title TEXT NOT NULL DEFAULT '',
                details_json TEXT NOT NULL DEFAULT '{}',
                ir_overrides_json TEXT NOT NULL DEFAULT '{}',
                last_journal TEXT NOT NULL DEFAULT '',
                updated_at REAL NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS ai_cache (
                cache_key TEXT PRIMARY KEY,
                model TEXT NOT NULL DEFAULT '',
                task TEXT NOT NULL DEFAULT '',
                response TEXT NOT NULL DEFAULT '',
                created_at REAL NOT NULL DEFAULT 0
            );
            CREATE INDEX IF NOT EXISTS idx_ai_cache_created ON ai_cache(created_at DESC);

            CREATE TABLE IF NOT EXISTS ai_fewshot (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                snippet TEXT NOT NULL,
                old_type TEXT NOT NULL DEFAULT '',
                new_type TEXT NOT NULL,
                journal TEXT NOT NULL DEFAULT '',
                created_at REAL NOT NULL DEFAULT 0
            );
            CREATE INDEX IF NOT EXISTS idx_ai_fewshot_created ON ai_fewshot(created_at DESC);
            """
        )
        try:
            st = p.stat()
            if st.st_size > 0:
                with _INIT_LOCK:
                    _INITIALIZED_DBS.add((str(p.resolve()), st.st_dev, st.st_ino))
        except OSError:
            pass
    else:
        conn.execute("PRAGMA synchronous=NORMAL")
    return conn


def _norm_text(s: str) -> str:
    return _PUNCT_WS_RE.sub("", (s or "").strip()).lower()


def text_fingerprint(text: str) -> str:
    """对段落纯文本生成稳定指纹，用于在返修稿中精准匹配手工纠偏过的结构块。"""
    norm = " ".join((text or "").split()).strip()
    if not norm:
        return ""
    return hashlib.sha1(norm.encode("utf-8")).hexdigest()[:16]


def extract_manuscript_title(ir: dict | None, original_name: str = "") -> str:
    """优先提取 IR 中的中文/英文标题，缺省时返回去掉返修版本后缀的文件名主干。"""
    blocks = (ir or {}).get("blocks") or []
    for target_type in ("title", "english_title"):
        for b in blocks:
            if isinstance(b, dict) and b.get("type") == target_type:
                t = " ".join(str(b.get("text") or "").split()).strip()
                if len(_norm_text(t)) >= 4:
                    return t[:120]
    stem = Path(original_name or "").stem.strip()
    cleaned = _REV_SUFFIX_RE.sub("", stem).strip(" _-—")
    return (cleaned or stem or "未命名稿件")[:120]


def manuscript_key(ir: dict | None, original_name: str = "") -> tuple[str, str]:
    """返回 (mkey, display_title)，将同一篇论文的各轮返修稿映射到同一记忆键。"""
    title = extract_manuscript_title(ir, original_name)
    norm = _norm_text(title)
    if not norm:
        return "", ""
    digest = hashlib.sha1(norm.encode("utf-8")).hexdigest()[:16]
    return f"ms_{digest}", title


# ---------------------------------------------------------------- 审稿返修记忆
def load_manuscript_profile(work_dir: Path | str, mkey: str) -> dict | None:
    if not mkey or not _db_path(work_dir).exists():
        return None
    try:
        conn = _connect(work_dir)
        try:
            row = conn.execute(
                "SELECT mkey, title, details_json, ir_overrides_json, last_journal, updated_at "
                "FROM manuscript_profiles WHERE mkey = ?",
                (mkey,),
            ).fetchone()
            if not row:
                return None
            return {
                "mkey": row["mkey"],
                "title": row["title"],
                "details": json.loads(row["details_json"] or "{}"),
                "ir_overrides": json.loads(row["ir_overrides_json"] or "{}"),
                "last_journal": row["last_journal"],
                "updated_at": row["updated_at"],
            }
        finally:
            conn.close()
    except (sqlite3.Error, ValueError, OSError):
        return None


def save_manuscript_details(
    work_dir: Path | str,
    mkey: str,
    title: str,
    details: dict,
    *,
    journal: str = "",
) -> bool:
    """将本次提交的非空补录字段合并写入该篇稿件的返修记忆。"""
    if not mkey or not isinstance(details, dict):
        return False
    clean = {
        str(k): str(v).strip()
        for k, v in details.items()
        if isinstance(k, str) and isinstance(v, str) and v.strip()
    }
    if not clean:
        return False
    try:
        conn = _connect(work_dir)
        try:
            cur = conn.execute(
                "SELECT details_json, ir_overrides_json, last_journal FROM manuscript_profiles WHERE mkey = ?",
                (mkey,),
            ).fetchone()
            merged = json.loads(cur["details_json"]) if cur and cur["details_json"] else {}
            merged.update(clean)
            overrides_json = cur["ir_overrides_json"] if cur else "{}"
            last_j = journal or (cur["last_journal"] if cur else "")
            conn.execute(
                """
                INSERT INTO manuscript_profiles (mkey, title, details_json, ir_overrides_json, last_journal, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(mkey) DO UPDATE SET
                    title = excluded.title,
                    details_json = excluded.details_json,
                    last_journal = excluded.last_journal,
                    updated_at = excluded.updated_at
                """,
                (
                    mkey,
                    title[:120],
                    json.dumps(merged, ensure_ascii=False),
                    overrides_json,
                    last_j,
                    time.time(),
                ),
            )
            conn.commit()
            return True
        finally:
            conn.close()
    except (sqlite3.Error, ValueError, OSError):
        return False


def save_manuscript_overrides(
    work_dir: Path | str,
    mkey: str,
    title: str,
    ir: dict,
    overrides: dict,
) -> int:
    """将用户手工纠偏过的块类型按段落文本指纹写入返修记忆，返回记录条数。"""
    if not mkey or not isinstance(ir, dict) or not isinstance(overrides, dict):
        return 0
    by_idx = {}
    for pos, b in enumerate(ir.get("blocks") or []):
        if isinstance(b, dict):
            by_idx[b.get("idx", pos)] = b

    new_map: dict[str, str] = {}
    for raw_idx, raw_type in overrides.items():
        try:
            idx = int(raw_idx)
        except (TypeError, ValueError):
            continue
        t = str(raw_type or "").strip()
        if t not in ir_editor.EDITABLE_TYPE_KEYS:
            continue
        blk = by_idx.get(idx)
        if not blk or str(blk.get("type") or "") in ir_editor.NON_EDITABLE_TYPES:
            continue
        fp = text_fingerprint(str(blk.get("text") or ""))
        if fp:
            new_map[fp] = t

    if not new_map:
        return 0

    try:
        conn = _connect(work_dir)
        try:
            cur = conn.execute(
                "SELECT details_json, ir_overrides_json, last_journal FROM manuscript_profiles WHERE mkey = ?",
                (mkey,),
            ).fetchone()
            merged = json.loads(cur["ir_overrides_json"]) if cur and cur["ir_overrides_json"] else {}
            merged.update(new_map)
            details_json = cur["details_json"] if cur else "{}"
            last_j = cur["last_journal"] if cur else ""
            conn.execute(
                """
                INSERT INTO manuscript_profiles (mkey, title, details_json, ir_overrides_json, last_journal, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(mkey) DO UPDATE SET
                    title = excluded.title,
                    ir_overrides_json = excluded.ir_overrides_json,
                    updated_at = excluded.updated_at
                """,
                (
                    mkey,
                    title[:120],
                    details_json,
                    json.dumps(merged, ensure_ascii=False),
                    last_j,
                    time.time(),
                ),
            )
            conn.commit()
            return len(new_map)
        finally:
            conn.close()
    except (sqlite3.Error, ValueError, OSError):
        return 0


def apply_saved_overrides_to_ir(ir: dict, ir_overrides: dict | None) -> tuple[dict, int]:
    """在返修稿刚解析出 IR 时，自动还原上次手工确认过的段落结构类型（绝不改动正文）。"""
    if not isinstance(ir, dict) or not isinstance(ir_overrides, dict) or not ir_overrides:
        return ir, 0
    out = deepcopy(ir)
    blocks = out.get("blocks") or []
    restored = 0
    for b in blocks:
        if not isinstance(b, dict):
            continue
        cur_type = str(b.get("type") or "body")
        if cur_type in ir_editor.NON_EDITABLE_TYPES:
            continue
        fp = text_fingerprint(str(b.get("text") or ""))
        want = ir_overrides.get(fp) if fp else None
        if want and want in ir_editor.EDITABLE_TYPE_KEYS and want != cur_type:
            b["type"] = want
            b["manual_type"] = True
            b["memory_restored"] = True
            restored += 1
    if restored:
        counts = Counter(str(b.get("type") or "body") for b in blocks if isinstance(b, dict))
        stats = dict(out.get("stats") or {})
        for k in list(stats.keys()):
            if k in ir_editor.TYPE_LABELS or k in ir_editor.EDITABLE_TYPE_KEYS:
                stats.pop(k, None)
        stats.update(counts)
        out["stats"] = stats
        out["memory_restored_count"] = restored
    return out, restored


# ---------------------------------------------------------------- SQLite 任务索引
def sync_and_query_jobs(
    work_dir: Path | str,
    disk_rows: list[dict],
    *,
    q: str = "",
    status: str = "all",
    limit: int = 30,
) -> list[dict]:
    """将磁盘任务快照同步到 SQLite 并执行关键词/状态筛选查询；SQLite 异常时自动回退内存过滤。"""
    q_clean = (q or "").strip()
    st_clean = (status or "all").strip().lower()
    if st_clean not in ("all", "pinned", "rendered", "details", "failed"):
        st_clean = "all"

    try:
        conn = _connect(work_dir)
        try:
            disk_ids = {r["job"] for r in disk_rows}
            existing_ids = {
                row["job_id"] for row in conn.execute("SELECT job_id FROM jobs").fetchall()
            }
            stale_ids = existing_ids - disk_ids
            if stale_ids:
                conn.executemany(
                    "DELETE FROM jobs WHERE job_id = ?", [(jid,) for jid in stale_ids]
                )
            if disk_rows:
                conn.executemany(
                    """
                    INSERT INTO jobs (
                        job_id, original, journal, journal_name, stage,
                        pinned, failed, parse_failed, has_anon, audit_total,
                        created, mtime, mkey
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(job_id) DO UPDATE SET
                        original = excluded.original,
                        journal = excluded.journal,
                        journal_name = excluded.journal_name,
                        stage = excluded.stage,
                        pinned = excluded.pinned,
                        failed = excluded.failed,
                        parse_failed = excluded.parse_failed,
                        has_anon = excluded.has_anon,
                        audit_total = excluded.audit_total,
                        created = excluded.created,
                        mtime = excluded.mtime,
                        mkey = CASE WHEN excluded.mkey != '' THEN excluded.mkey ELSE jobs.mkey END
                    """,
                    [
                        (
                            r["job"],
                            r.get("original") or "",
                            r.get("journal_id") or "",
                            r.get("journal") or "",
                            r.get("stage") or "",
                            1 if r.get("pinned") else 0,
                            1 if r.get("failed") else 0,
                            1 if r.get("parse_failed") else 0,
                            1 if r.get("has_anon") else 0,
                            r.get("audit"),
                            r.get("created") or "",
                            float(r.get("mtime") or 0),
                            r.get("mkey") or "",
                        )
                        for r in disk_rows
                    ],
                )
            conn.commit()

            where = []
            params: list = []
            if q_clean:
                like = f"%{q_clean}%"
                where.append("(original LIKE ? OR journal_name LIKE ? OR journal LIKE ?)")
                params.extend([like, like, like])
            if st_clean == "pinned":
                where.append("pinned = 1")
            elif st_clean == "rendered":
                where.append("stage = 'rendered'")
            elif st_clean == "failed":
                where.append("(failed = 1 OR parse_failed = 1)")
            elif st_clean == "details":
                where.append("stage != 'rendered' AND failed = 0 AND parse_failed = 0")

            sql = "SELECT * FROM jobs"
            if where:
                sql += " WHERE " + " AND ".join(where)
            sql += " ORDER BY pinned DESC, mtime DESC LIMIT ?"
            params.append(int(limit))

            out = []
            for row in conn.execute(sql, params).fetchall():
                out.append({
                    "job": row["job_id"],
                    "original": row["original"],
                    "journal": row["journal_name"] or row["journal"],
                    "journal_id": row["journal"],
                    "created": row["created"],
                    "stage": row["stage"],
                    "failed": bool(row["failed"]),
                    "parse_failed": bool(row["parse_failed"]),
                    "has_anon": bool(row["has_anon"]),
                    "pinned": bool(row["pinned"]),
                    "audit": row["audit_total"],
                    "mtime": row["mtime"],
                    "mkey": row["mkey"],
                })
            return out
        finally:
            conn.close()
    except (sqlite3.Error, OSError):
        # 优雅回退内存筛选
        rows = list(disk_rows)
        if q_clean:
            ql = q_clean.lower()
            rows = [
                r for r in rows
                if ql in (r.get("original") or "").lower()
                or ql in (r.get("journal") or "").lower()
                or ql in (r.get("journal_id") or "").lower()
            ]
        if st_clean == "pinned":
            rows = [r for r in rows if r.get("pinned")]
        elif st_clean == "rendered":
            rows = [r for r in rows if r.get("stage") == "rendered"]
        elif st_clean == "failed":
            rows = [r for r in rows if r.get("failed") or r.get("parse_failed")]
        elif st_clean == "details":
            rows = [r for r in rows if r.get("stage") != "rendered" and not r.get("failed") and not r.get("parse_failed")]
        rows.sort(key=lambda r: (not r.get("pinned"), -float(r.get("mtime") or 0)))
        return rows[:limit]


def delete_job_record(work_dir: Path | str, job_id: str) -> None:
    if not job_id or not _db_path(work_dir).exists():
        return
    try:
        conn = _connect(work_dir)
        try:
            conn.execute("DELETE FROM jobs WHERE job_id = ?", (job_id,))
            conn.commit()
        finally:
            conn.close()
    except (sqlite3.Error, OSError):
        pass


# ---------------------------------------------------------------- AI 响应缓存 & Few-shot 闭环
def get_ai_cache(work_dir: Path | str, cache_key: str, *, ttl_seconds: int = 86400 * 7) -> str | None:
    """读取未过期的 AI 响应缓存，命中返回原响应字符串，未命中返回 None。"""
    if not work_dir or not cache_key or not _db_path(work_dir).exists():
        return None
    try:
        conn = _connect(work_dir)
        try:
            row = conn.execute(
                "SELECT response, created_at FROM ai_cache WHERE cache_key = ?",
                (cache_key,),
            ).fetchone()
            if not row:
                return None
            if ttl_seconds > 0 and (time.time() - float(row["created_at"] or 0)) > ttl_seconds:
                return None
            return str(row["response"] or "")
        finally:
            conn.close()
    except (sqlite3.Error, OSError):
        return None


def set_ai_cache(
    work_dir: Path | str,
    cache_key: str,
    model: str,
    task: str,
    response: str,
    *,
    max_entries: int = 500,
) -> None:
    """写入 AI 响应缓存，并按时间裁剪超量旧记录。"""
    if not work_dir or not cache_key or not response:
        return
    try:
        conn = _connect(work_dir)
        try:
            conn.execute(
                "INSERT OR REPLACE INTO ai_cache (cache_key, model, task, response, created_at) "
                "VALUES (?, ?, ?, ?, ?)",
                (cache_key, str(model or ""), str(task or ""), str(response), time.time()),
            )
            if max_entries > 0:
                conn.execute(
                    "DELETE FROM ai_cache WHERE cache_key NOT IN "
                    "(SELECT cache_key FROM ai_cache ORDER BY created_at DESC LIMIT ?)",
                    (int(max_entries),),
                )
            conn.commit()
        finally:
            conn.close()
    except (sqlite3.Error, OSError):
        pass


def record_fewshot_examples(
    work_dir: Path | str,
    examples: list[dict],
    *,
    journal: str = "",
    max_entries: int = 120,
) -> int:
    """记录用户在 IR 大纲里手工纠偏的段落片段与正确类型，供后续 AI 分类作动态 Few-shot。"""
    if not work_dir or not examples:
        return 0
    saved = 0
    now = time.time()
    try:
        conn = _connect(work_dir)
        try:
            for ex in examples:
                if not isinstance(ex, dict):
                    continue
                snip = " ".join(str(ex.get("snippet") or ex.get("text") or "").split()).strip()[:80]
                new_t = str(ex.get("new_type") or ex.get("type") or "").strip()
                old_t = str(ex.get("old_type") or "").strip()
                if not snip or not new_t:
                    continue
                conn.execute(
                    "INSERT INTO ai_fewshot (snippet, old_type, new_type, journal, created_at) "
                    "VALUES (?, ?, ?, ?, ?)",
                    (snip, old_t, new_t, str(journal or ex.get("journal") or ""), now),
                )
                saved += 1
            if saved and max_entries > 0:
                conn.execute(
                    "DELETE FROM ai_fewshot WHERE id NOT IN "
                    "(SELECT id FROM ai_fewshot ORDER BY created_at DESC LIMIT ?)",
                    (int(max_entries),),
                )
            conn.commit()
        finally:
            conn.close()
    except (sqlite3.Error, OSError):
        return 0
    return saved


def recent_fewshot_examples(work_dir: Path | str, *, limit: int = 8) -> list[dict]:
    """取最近去重后的手工纠偏样例（按时间倒序），用于注入 AI 分类提示词。"""
    if not work_dir or not _db_path(work_dir).exists():
        return []
    try:
        conn = _connect(work_dir)
        try:
            rows = conn.execute(
                "SELECT snippet, old_type, new_type, journal FROM ai_fewshot "
                "ORDER BY created_at DESC LIMIT ?",
                (max(1, int(limit) * 3),),
            ).fetchall()
        finally:
            conn.close()
    except (sqlite3.Error, OSError):
        return []
    out = []
    seen = set()
    for r in rows:
        key = (r["snippet"], r["new_type"])
        if key in seen:
            continue
        seen.add(key)
        out.append({
            "snippet": r["snippet"],
            "old_type": r["old_type"],
            "new_type": r["new_type"],
            "journal": r["journal"],
        })
        if len(out) >= limit:
            break
    return out
