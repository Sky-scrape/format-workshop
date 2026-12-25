"""论文格式转换 · 本地 Web 应用

两段式流水线（对应 DESIGN §10.2 的执行顺序）：

    POST /convert            上传 → 解析 → 投稿体检            → 302 /job/<id>/details
    GET  /job/<id>/details   个人信息与缺失要件补录（预填已有值）
    POST /job/<id>/details   注入补录内容 → 渲染 → 审计          → 302 /result/<id>
    GET  /result/<id>        成品、报告、换刊重排、差异表入口

其余路由：
    GET  /journals                      期刊规则库
    GET  /query                         论文格式查询（单刊深查 / 多刊对比）
    GET  /history                       本机最近的转换记录
    GET  /job/<id>/diff?to=<jid>        两本刊的规则差异
    POST /job/<id>/retry                同一稿件换刊重排
    GET  /job/<id>/download/<kind>      带可读文件名的下载
    GET  /journal/<jid>/spec            期刊格式规格页
    GET  /journal/<jid>/sample(.pdf)    期刊版式样板（docx 下载 / PDF 内联预览）
"""

import argparse
import importlib
import json
import logging
import os
import re
import shutil
import subprocess
import sys

_ORIG_SUBPROCESS_RUN = subprocess.run
import threading
import time
import traceback
import uuid
import webbrowser
from functools import wraps
from logging.handlers import RotatingFileHandler
from pathlib import Path
from urllib.parse import quote

from flask import (Flask, abort, jsonify, redirect, render_template, request,
                   send_file, send_from_directory, url_for)

# pythonw.exe 下没有控制台，sys.stdout/stderr 是 None，print() 会直接抛错；
# 后台启动正是走 pythonw，所以进来先兜住这两个流：换成一个不打开任何文件
# 的空设备写入器（等价于写到 NUL，但没有文件句柄）。
class _DevNull:
    def write(self, s):
        return len(s)

    def flush(self):
        pass


if sys.stdout is None:
    sys.stdout = _DevNull()
if sys.stderr is None:
    sys.stderr = _DevNull()

ROOT = Path(__file__).resolve().parent
PY = sys.executable

sys.path.insert(0, str(ROOT / "tools"))
import app_paths        # noqa: E402  可写数据目录（只读安装时回退到用户目录）
import inproc_runner    # noqa: E402  核心流水线进程内调度器

# 程序目录可写（绿色包/开发版）时数据仍留在程序目录；装到 Program Files
# 这类只读位置时回退到 %LOCALAPPDATA%\格式工坊，普通用户也能跑。
def data_root():
    """跟随 ROOT 动态解析：测试会 monkeypatch ROOT，不能钉死在 import 时。"""
    return app_paths.data_root(ROOT)


DATA_ROOT = data_root()

RULES_DIR = ROOT / "rules" / "journal"
DRAFT_DIR = RULES_DIR / "_drafts"
WORK = DATA_ROOT / "outputs" / "web"
JOB_RE = re.compile(r"^[0-9a-f]{12}$")
JID_RE = re.compile(r"^[a-z0-9_]{2,24}$")
JOB_TTL = 24 * 3600
STEP_TIMEOUT = 300

import ai_assist        # AI 配置与调用
import atomic_io        # 原子写（小配置文件）
import author_profile   # 本机作者档案（默认关闭，可一键清除）
import citation_ref     # 中文拼音 / GB2312 排序键共享
import details_helper   # 补录字段清单、缺件判定与上下文构建
import docx_meta        # DOCX 元数据隐私闸门
import extract_journal  # 稿约 PDF → 规则集草稿
import jobstore         # 任务目录读写原语（2026-11-13 拆分）
import journal_catalog  # 期刊规则集加载、拼音排序与签名缓存
import ocr              # PDF 取文（文字层优先，缺则 OCR）
import pipeline_runner  # 两段式解析体检与补录渲染交付流水线
import query_view       # 格式查询与换刊差异视图格式化
import web_jobs         # 任务转换流水线、补录、结果、下载与历史路由
import web_journals     # 期刊草稿、稿约抽取、复核与事务性发布路由
import web_lifecycle    # 服务日志、端口探测、脱离启动与生命周期钩子
import web_query        # 期刊规则库、样张预览、格式查询与换刊差异路由
import web_settings     # 设置页（AI 接入、作者档案、桌面壳偏好）路由
import word_com         # 老 .doc 嗅探与本机 Word/WPS/LibreOffice 转换

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 80 * 1024 * 1024
app.config["TEMPLATES_AUTO_RELOAD"] = (os.environ.get("PAPER_DEV") == "1")

# 服务只绑 127.0.0.1，但绑定挡不住两件事：用户浏览器里第三方页面对本机的跨站
# 表单 POST（简单请求无预检），以及 DNS rebinding 把攻击者域名解析到回环地址。
# 这两条都在进入任何路由之前拦下。
LOCAL_HOSTS = {"127.0.0.1", "localhost", "::1"}
MUTATING_METHODS = {"POST", "PUT", "PATCH", "DELETE"}


def _is_local_host(host_header):
    """取 Host 头里的主机名（去端口、去 IPv6 方括号）判断是否本机。"""
    h = (host_header or "").strip().lower()
    if h.startswith("["):
        h = h[1:].split("]", 1)[0]
    elif ":" in h:
        h = h.rsplit(":", 1)[0]
    return h in LOCAL_HOSTS


@app.after_request
def _add_security_headers(resp):
    """本地服务也补基本浏览器防线；不限制内联脚本，报告预览 iframe 仍可用。"""
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    resp.headers.setdefault("Referrer-Policy", "no-referrer")
    resp.headers.setdefault("Content-Security-Policy",
                            "frame-ancestors 'self'; base-uri 'self'; object-src 'none'")
    # 稿件、审计与设置都含本机私密内容；静态资源不属于敏感面，仍允许缓存。
    if not request.path.startswith("/static/"):
        resp.headers.setdefault("Cache-Control", "no-store")
    return resp


@app.before_request
def _reject_remote_and_cross_site():
    """只接受本机自发、本站发起的请求。

    ① Host 必须是回环地址：Host 是别的域名只可能是 rebinding，一律 403。
    ② 写操作（POST 等）带了 Sec-Fetch-Site 且不是 same-origin 就 403——
       现代浏览器跨站表单必带 cross-site；curl / 本机脚本不带这个头，不受影响。
       GET 不拦：地址栏、书签打开页面时该头是 none，拦了就没法正常进入。
    """
    if not _is_local_host(request.host):
        app.logger.warning("拒绝非本机 Host 的请求：%s %s", request.method, request.path)
        return "拒绝访问：本服务只在本机（127.0.0.1）开放。", 403
    if request.method in MUTATING_METHODS:
        site = (request.headers.get("Sec-Fetch-Site") or "").strip().lower()
        if site and site != "same-origin":
            app.logger.warning("拒绝跨站写请求：%s %s（Sec-Fetch-Site: %s）",
                               request.method, request.path, site)
            return "拒绝访问：不接受来自其他网站的提交。", 403
    return None

AUTH_LABEL = query_view.AUTH_LABEL
AUTH_CLASS = query_view.AUTH_CLASS
STATUS_LABEL = query_view.STATUS_LABEL
QUERY_MAX = query_view.QUERY_MAX
QUERY_SECTIONS = query_view.QUERY_SECTIONS
_mark_diffs = query_view.mark_diffs
_abstract_card = query_view._abstract_card
_fmt_line = query_view._fmt_line
_fmt_limit = query_view._fmt_limit
_style_txt = query_view._style_txt

REPORT_FILES = {"triage": "triage.html", "audit": "audit.html",
                "preflight": "preflight.html"}

DETAIL_FIELDS = details_helper.DETAIL_FIELDS
FOOTER_FIELDS = details_helper.FOOTER_FIELDS
DETAIL_FIELD_MAX = details_helper.DETAIL_FIELD_MAX
REJECT_IDS_MAX = details_helper.REJECT_IDS_MAX


# ---------------------------------------------------------------- 数据加载
# 规则集读取、排序与签名缓存已拆至 tools/journal_catalog.py，保留同名薄封装兼容测试 monkeypatch。

_JOURNALS_CACHE = journal_catalog._JOURNALS_CACHE
_JOURNALS_CACHE_LOCK = journal_catalog._JOURNALS_CACHE_LOCK


def rules_of(jid):
    return journal_catalog.rules_of(sys.modules[__name__], jid)


def _pinyin_key(text):
    return journal_catalog.pinyin_key(sys.modules[__name__], text)


def _gb_sort_key(text):
    """中文按 GB2312 一级字近似拼音排序（复用 citation_ref.gb_sort_key）。"""
    return citation_ref.gb_sort_key(text)


def _load_journals_uncached():
    return journal_catalog.load_journals_uncached(sys.modules[__name__])


def _journals_signature():
    return journal_catalog.journals_signature(sys.modules[__name__])


def load_journals():
    return journal_catalog.load_journals(sys.modules[__name__])


def journal_groups(items=None):
    return journal_catalog.journal_groups(sys.modules[__name__], items=items)


def journal_by_id(jid):
    return journal_catalog.journal_by_id(sys.modules[__name__], jid)


_LAZY_IMPORT_LOCK = threading.Lock()


def _lazy_module(name):
    """tools/ 下的重模块按需加载一次。

    sys.path 已在模块顶部挂好 tools/，这里用标准 import 而不是
    spec_from_file_location 再插一次路径：后者并发首调时每个线程各自 exec
    一份模块对象，虽然后面会覆盖 sys.modules 同名项，但先拿到的调用方仍
    攥着旧实例——运行期闸与测试夹具本该共用同一份判定（见 text_guard 的
    模块头），多实例就是两份实现。双检锁只让一个线程真正执行 import。
    """
    mod = sys.modules.get(name)
    if mod is not None:
        return mod
    with _LAZY_IMPORT_LOCK:
        return importlib.import_module(name)


_cr = None


def compliance():
    """按需加载体检模块，复用它的判定逻辑，避免 Web 层再写一遍。"""
    global _cr
    if _cr is None:
        _cr = _lazy_module("compliance_report")
    return _cr


_tg = None


def text_guard():
    """按需加载文字白名单守卫：运行期与测试共用同一份判定（tests/conftest.py
    转出的也是这个模块），避免「测试守得住、上线没人守」的两份实现。"""
    global _tg
    if _tg is None:
        _tg = _lazy_module("text_guard")
    return _tg


# ---------------------------------------------------------------- 任务目录

def remove_job_dir(d):
    """在持有任务锁时删除目录；渲染中返回 False，删除失败如实抛出。

    绝不能先 pop 锁再 rmtree：旧锁仍被渲染线程持有时，新请求会拿到第二把锁。
    """
    lock = job_lock(d.name)
    if not lock.acquire(blocking=False):
        return False
    try:
        if d.exists():
            shutil.rmtree(d)
        with _JOB_LOCKS_GUARD:
            if _JOB_LOCKS.get(d.name) is lock:
                _JOB_LOCKS.pop(d.name, None)
        return True
    finally:
        lock.release()


def _is_pinned(d):
    """任务被用户手动置顶保留时免受 24 小时 TTL 自动清理。"""
    m = read_json_safe(Path(d) / "meta.json")
    return isinstance(m, dict) and bool(m.get("pinned"))


def sweep(now=None):
    now = time.time() if now is None else now
    if not WORK.exists():
        return
    for d in WORK.iterdir():
        try:
            # 只清任务目录，outputs/web 下若有其他人工目录不能按年龄误删；置顶任务跳过。
            if (d.is_dir() and JOB_RE.match(d.name)
                    and now - d.stat().st_mtime > JOB_TTL
                    and not _is_pinned(d)):
                remove_job_dir(d)       # 忙碌任务保留，本轮完成后再按新 mtime 判断
        except OSError:
            continue


def job_dir(job):
    if not JOB_RE.match(job or ""):
        abort(404)
    d = WORK / job
    try:
        expired = (d.is_dir()
                   and time.time() - d.stat().st_mtime > JOB_TTL
                   and not _is_pinned(d))
    except OSError:
        expired = False
    if expired:
        sweep()
        abort(404)                      # 删除被占用也不能让过期内容继续可下载
    if not d.is_dir():
        abort(404)
    return d


# 任务目录的读写原语在 tools/jobstore.py（2026-11-13 拆分）：与 Flask 解耦，
# 坏文件兜底与原子写的口径只有一份。写入口在 app 层薄包一层，把
# replace_with_retry 按调用时的模块属性传下去——测试 monkeypatch 它来观察
# 临时名，默认绑定在 jobstore 里就看不见了。
from jobstore import (  # noqa: E402,F401  （公开名，供路由与测试 import）
    read_json, read_json_safe, read_meta, replace_with_retry,
)


def _write_text_atomic(path, text):
    """文本原子写薄封装（复用 atomic_io.write_text）。"""
    return atomic_io.write_text(path, text)


def write_json_atomic(path, data):
    """JSON 原子写；替换实现取模块级 replace_with_retry（可被测试替换）。"""
    return jobstore.write_json_atomic(path, data, replace=replace_with_retry)


def write_meta(d, meta):
    """meta.json 原子写，并支持同任务的并发写者。"""
    write_json_atomic(d / "meta.json", meta)


# ---------------------------------------------------------------- 错误翻译

class ConvertError(Exception):
    def __init__(self, title, hint, detail=""):
        super().__init__(title)
        self.title, self.hint, self.detail = title, hint, detail


class RenderBusy(ConvertError):
    """同任务的上一次渲染还没结束：这个请求被挡在门外。

    做成 ConvertError 的子类，路由的 except 链照常能接住；但必须排在
    ConvertError 之前处理——忙碌态的处置是「直接响应、绝不落笔」，因为
    此刻另一轮渲染正在写现场文件（见 busy_page）。
    """

    def __init__(self, job):
        super().__init__("正在处理中",
                         "这个任务上一次排版还没有结束，请稍候片刻后刷新页面，"
                         "不要重复提交。")


_JOB_LOCKS = {}
_JOB_LOCKS_GUARD = threading.Lock()
_PROGRESS = {}
_PROGRESS_LOCK = threading.Lock()
_PROGRESS_TOKEN_RE = re.compile(r"^[0-9a-zA-Z_-]{4,40}$")


def set_progress(token, label, step="", done=False):
    """记录真实后端执行阶段，供前端轮询展示（绝不伪造百分比）。"""
    if not token or not _PROGRESS_TOKEN_RE.match(str(token)):
        return
    now = time.time()
    with _PROGRESS_LOCK:
        if len(_PROGRESS) > 200:
            stale = [k for k, v in _PROGRESS.items() if now - v.get("ts", 0) > 600]
            for k in stale:
                _PROGRESS.pop(k, None)
        _PROGRESS[str(token)] = {"step": step, "label": label, "done": bool(done), "ts": now}


def get_progress(token):
    if not token or not _PROGRESS_TOKEN_RE.match(str(token)):
        return None
    with _PROGRESS_LOCK:
        cur = _PROGRESS.get(str(token))
        return dict(cur) if cur else None


@app.route("/api/progress/<token>")
def api_progress(token):
    info = get_progress(token)
    if not info:
        return jsonify(step="", label="", done=False)
    return jsonify(step=info["step"], label=info["label"], done=info["done"])


def job_lock(job):
    """每个任务一把渲染锁。服务 threaded=True，双击提交会让两个请求同时
    进入 stage_render 互删互写同一批成品，产出与审计可能来自不同轮。"""
    with _JOB_LOCKS_GUARD:
        return _JOB_LOCKS.setdefault(job, threading.Lock())


def conversion_running():
    """此刻是否有任务真的在处理：解析/排版线程持着任务锁。

    stage_parse / stage_render 全程持锁（含编排 Office 的子进程），锁被
    持有 = 转换正在跑；锁还在 _JOB_LOCKS 里但没人持（上一轮结束后的残留）
    不算忙。桌面壳的关窗确认用：转换线程会被 os._exit 连同成果一起硬杀，
    关窗前必须先问引擎忙不忙。journal:{jid} 的锁也一并计入——新建刊的
    AI 抽取同样是几分钟量级的在途工作。
    """
    with _JOB_LOCKS_GUARD:
        locks = list(_JOB_LOCKS.values())
    for lock in locks:
        if not lock.acquire(blocking=False):
            return True
        lock.release()
    return False


def busy_page(err):
    """「正在处理」页。与 fail_page 的关键差别：不写 error.json / meta——
    此刻另一轮渲染正在写这些文件，任何落笔都会把两轮的现场搅在一起。"""
    return render_template("error.html", code="…", title=err.title, hint=err.hint), 200


def busy_409(title, hint):
    """「正忙」页的 409 版本：文案由调用点给，状态码标明此刻不能做。"""
    return render_template("error.html", code="…", title=title, hint=hint), 409


def job_read_locked(view):
    """下载/报告预览与任务写锁互斥，避免读到跨轮提交窗口。"""
    @wraps(view)
    def wrapped(job, *args, **kwargs):
        if not JOB_RE.match(job or ""):
            return view(job, *args, **kwargs)
        job_dir(job)  # 先做过期清理；若进入视图后才做，会与这里的读锁自相排斥
        lock = job_lock(job)
        if not lock.acquire(blocking=False):
            return busy_409(
                "任务正在更新",
                "排版或重解析尚未结束，请稍候再下载或预览，以免拿到不同轮次的文件。")
        try:
            return view(job, *args, **kwargs)
        finally:
            lock.release()
    return wrapped


_TIMEOUT_MSG = ("转换超时",
                ("这份稿件可能体积过大或图片特别多。请确认文件小于 80 MB，"
                 "或删掉冗余的嵌入图片后重试。"))


def explain(raw):
    # 超时必须先于正则：run() 直接把 TimeoutExpired 实例传进来，re.search
    # 对非字符串必抛 TypeError，超时友好页就永远出不来
    if isinstance(raw, subprocess.TimeoutExpired):
        return _TIMEOUT_MSG
    t = raw or ""
    if re.search(r"BadZipFile|not a zip|PackageNotFound|zipfile", t):
        return ("这份文件打不开",
                ("它可能不是真正的 DOCX（例如把 .doc 后缀直接改成了 .docx），或者文件已损坏。"
                 "用 Word 打开后「另存为」一份新的 .docx，通常就能解决。"))
    if "TimeoutExpired" in t or "timed out" in t:
        return _TIMEOUT_MSG
    if re.search(r"KeyError|IndexError|TypeError|AttributeError", t):
        return ("稿件结构超出当前识别范围",
                ("可能是封面、文本框或多级列表的结构比较特殊。可以先把可疑的封面页简化后重试，"
                 "或把下方技术细节发给开发者排查。"))
    return ("转换没有完成",
            "处理途中出现异常，你的原稿没有被修改。可以重试一次，或换一本期刊再试。")


def run(args):
    if subprocess.run is _ORIG_SUBPROCESS_RUN and inproc_runner.can_run(args):
        rc, stdout, stderr = inproc_runner.run_inproc(args)
        if rc != 0:
            raw = (stderr or stdout or "")
            raise ConvertError(*explain(raw), detail=raw.strip()[-1500:])
        return stdout
    try:
        r = subprocess.run([PY] + [str(a) for a in args], check=False, capture_output=True,
                           text=True, cwd=ROOT, timeout=STEP_TIMEOUT,
                           encoding="utf-8", errors="replace")
    except subprocess.TimeoutExpired as e:
        raise ConvertError(*explain(e)) from e
    if r.returncode != 0:
        raw = (r.stderr or r.stdout or "")
        raise ConvertError(*explain(raw), detail=raw.strip()[-1500:])
    return r.stdout


SOFFICE = list(word_com.SOFFICE)
DOC2DOCX_PS1 = ROOT / "tools" / "doc2docx.ps1"
DOC_CONVERT_TIMEOUT = word_com.DOC_CONVERT_TIMEOUT


def _com_convert(src, out, prog_id):
    return word_com.com_convert(
        src, out, prog_id,
        ps1_path=DOC2DOCX_PS1, logger=app.logger, timeout=DOC_CONVERT_TIMEOUT,
    )


def _sniff_doc(src):
    return word_com.sniff_doc(src)


def doc_to_docx(src, d):
    return word_com.doc_to_docx(
        src, d,
        error_cls=ConvertError,
        ps1_path=DOC2DOCX_PS1,
        soffice_candidates=SOFFICE,
        logger=app.logger,
        timeout=DOC_CONVERT_TIMEOUT,
        com_fn=_com_convert,
    )


# ---------------------------------------------------------------- 流水线
# 解析体检与渲染交付编排已拆至 tools/pipeline_runner.py，保留同名薄封装兼容测试 monkeypatch。

def stage_parse(d, jid, original):
    return pipeline_runner.stage_parse(sys.modules[__name__], d, jid, original)


def _stage_parse(d, jid, original):
    return pipeline_runner._stage_parse(sys.modules[__name__], d, jid, original)


def _run_preflight(d, jid):
    return pipeline_runner._run_preflight(sys.modules[__name__], d, jid)


def _check_meta(path, strict_people=False):
    return pipeline_runner._check_meta(sys.modules[__name__], path, strict_people=strict_people)


def _cleanup_staging(d):
    return pipeline_runner._cleanup_staging(sys.modules[__name__], d)


def _guard_product_text(d, src, filled_docx, out_docx, render_ir, audit_json, rules_data):
    return pipeline_runner._guard_product_text(
        sys.modules[__name__], d, src, filled_docx, out_docx, render_ir, audit_json, rules_data)


def stage_render(d, jid, original, prepare=None):
    return pipeline_runner.stage_render(sys.modules[__name__], d, jid, original, prepare=prepare)


def _stage_render(d, jid, original):
    return pipeline_runner._stage_render(sys.modules[__name__], d, jid, original)


def _scrub_local_paths(text):
    """技术细节脱敏：traceback / format_exc / 子进程 stderr 里的本机
    绝对路径会原样进 error.json 并渲染到失败页，页面还引导转发给开发者——
    贴公开 issue 即泄露目录结构（解释器目录还带 C:\\Users\\<用户名>）。
    落盘与渲染前统一把仓库根、用户主目录与解释器安装目录替换成「.」；
    正斜杠写法（as_posix / 手拼路径）一并替换。异常信息本身保留，只抹路径。

    解释器目录（SCRUBEXE）：标准库帧的路径形如 <prefix>\\Lib\\traceback.py，
    只抹仓库根与主目录时仍会残留安装盘的目录结构。
    """
    if not text:
        return text
    exe_dir = Path(sys.executable).parent
    seen = set()
    for p in (ROOT, Path.home(), Path(sys.prefix), exe_dir):
        for s in (str(p), p.as_posix()):
            if s and s != "." and s not in seen:
                seen.add(s)
                text = text.replace(s, ".")
    return text


def fail_page(d, err, journals=None):
    meta = read_meta(d)
    err.detail = _scrub_local_paths(err.detail)   # error.json 与页面同一份 detail
    write_json_atomic(d / "error.json",
                      {"title": err.title, "hint": err.hint, "detail": err.detail})
    # stage 不在这里改成 failed：重渲染失败的任务旧一轮已完好落位（回滚
    # 契约要求回滚后 meta 逐字节不变，stage 仍是 rendered、成品可下载），
    # 一律标「失败」会把可用成品藏起来。失败态由 history 按
    # 「error.json 在场且无可用成品」推导（见 history 路由）。
    write_meta(d, meta)
    return render_template("failed.html", job=d.name, err=err, meta=meta,
                           journals=journals if journals is not None else load_journals(),
                           selected=meta.get("journal"),
                           # IR 不存在 = 解析就没成功过：换刊重试不可能有用，
                           # 页面要给「重新上传」的出路而不是诱导再试
                           can_retry=isinstance(read_json_safe(d / "manuscript.ir.json"), dict)), 200


# ---------------------------------------------------------------- 补录页数据

MISSING_TO_FIELD = details_helper.MISSING_TO_FIELD
BLOCK_LABEL = details_helper.BLOCK_LABEL
PLACEMENT_GROUPS = details_helper.PLACEMENT_GROUPS
PLACEMENT_ALIASES = details_helper.PLACEMENT_ALIASES


def _rows_raw(d, rules, strict=False):
    """跑一遍体检取 rows_raw。坏 IR / 坏规则只让这一页没有缺件提示，
    不能把补录页整页拖成 500——与 fail_page 的降级口径一致。

    strict=True 专给补录页提交时的阻断判断：这时「查不到」不能当成「没有
    缺件」放行渲染（失败开放），异常交给调用方按失败页处理。展示型调用
    （details_context）仍用宽松口径，页面少一块缺件提示好过整页 500。
    """
    ir = read_json(d / "manuscript.ir.json", {}) or {}
    try:
        return compliance().check(ir, rules).get("rows_raw") or []
    except Exception:  # noqa: BLE001 —— 体检失败不该挡住补录页
        if strict:
            raise
        return []


def blocking_details(rows_raw, data, rules=None):
    """会阻断排版的必备要件，带补录页锚点。"""
    return details_helper.blocking_details(
        rows_raw, data, rules, compliance_mod=compliance())


def blocking_missing(rows_raw, data, rules=None):
    """列出会阻断开始排版的「稿件本体必备要件」。"""
    return details_helper.blocking_missing(
        rows_raw, data, rules, compliance_mod=compliance())


def optional_missing(rows_raw):
    """该刊要求但非必填、稿子里也没有的块：补录页留空即可跳过。"""
    return details_helper.optional_missing(rows_raw, compliance_mod=compliance())


def _author_page_enabled(rules):
    return details_helper.author_page_enabled(rules)


def _footnote_fields(rules):
    return details_helper.footnote_fields(rules)


def author_info_handoff(old, new, saved=None):
    return details_helper.author_info_handoff(old, new, saved)


def author_page_handoff_text(old, saved=None):
    return details_helper.author_page_handoff_text(old, saved)


def author_page_fields(rules, saved=None):
    return details_helper.author_page_fields(rules, saved)


def placement_groups(rules):
    return details_helper.placement_groups(rules)


def _preflight_summary(raw):
    return details_helper.preflight_summary(raw)


def details_context(d, meta):
    jid = meta.get("journal", "")
    rules = rules_of(jid) or {}
    rows_raw = _rows_raw(d, rules)
    ctx = details_helper.build_details_context(
        d, meta, rules=rules, rows_raw=rows_raw, compliance_mod=compliance())
    ctx["journal"] = meta.get("journal_name", jid)
    return ctx


# ---------------------------------------------------------------- 页面

@app.route("/")
def index():
    return render_template("index.html", journal_count=len(load_journals()))


@app.route("/favicon.ico")
def favicon():
    """浏览器不带 <link> 也会来要这个路径；--app 窗口的任务栏图标同样取自它。

    真文件在 static/favicon.ico（tools/make_icon.py 生成）；旧的内联 SVG
    data-URI 在独立窗口壳里支持不稳，ICO 是全场景兜住的格式。
    """
    return send_from_directory(ROOT / "static", "favicon.ico")


def render_workspace(error=None, preselect=""):
    """工作台只有这一个入口：报错页也必须带全期刊列表。

    曾经 @app.route("/workspace") 与 /convert 的报错分支各写一遍 render_template，
    报错分支漏了 groups 和 default_id —— 页面能出来，但「选择期刊」里一本都没有，
    一个单选也勾不上，用户就卡在死页上再也提交不了。
    """
    items = load_journals()
    known = {j["id"] for j in items}
    default_id = preselect if preselect in known else (items[0]["id"] if items else "")
    return render_template("workspace.html", journals=items, groups=journal_groups(items),
                           error=error, default_id=default_id, preselect=preselect)


@app.route("/workspace")
def workspace():
    jid = request.args.get("journal") or ""
    if jid and not JID_RE.match(jid):    # 预选参数也要过体例：不合法 → 400
        abort(400)
    return render_workspace(preselect=jid if (RULES_DIR / f"{jid}.json").exists() else "")



APP_VERSION = "1.0.3"       # 版本真源：构建脚本经 tools/app_version.py 解析这里


@app.route("/healthz")
def healthz():
    """服务身份标记：app_ctl start 靠它认出端口上的是不是自家服务。

    端口活≠自家服务：映像名核对认不出「5000 上的另一个 python 应用」，
    /healthz 的应答带身份标记（tools/app_ctl.py 的 HEALTHZ_MARK），对得上
    才算自家的。只回常量——不碰盘、不碰引擎，也不暴露路径之外的信息。
    """
    return {"app": "geshi-gongfang", "version": APP_VERSION}


@app.context_processor
def inject_version():
    """状态栏（桌面壳）与帮助弹窗都要展示版本号。"""
    return {"app_version": APP_VERSION}


@app.context_processor
def inject_ai_state():
    """每个页面都要知道 AI 开没开：导航要显示状态，「本地安全」的措辞也要跟着变。"""
    try:
        cfg = ai_assist.load_config()
        return {"ai_on": ai_assist.available(cfg),
                "ai_enabled": bool(cfg.get("enabled")),
                "ai_send_mode": cfg.get("send_mode") or "snippet"}
    except Exception:
        return {"ai_on": False, "ai_enabled": False, "ai_send_mode": "snippet"}


# ---------------------------------------------------------------- 设置页与新建期刊
# 路由实现已拆至 tools/web_settings.py 与 tools/web_journals.py，保持原端点名注册。

def _ai_form():
    return web_settings._ai_form(sys.modules[__name__])


def draft_dir(jid):
    return web_journals.draft_dir(sys.modules[__name__], jid)


def draft_list():
    return web_journals.draft_list(sys.modules[__name__])


def _draft_report(d):
    return web_journals._draft_report(sys.modules[__name__], d)


def _draft_ctx(jid, rules, report, error=None):
    return web_journals._draft_ctx(sys.modules[__name__], jid, rules, report, error)


def remember_details(d, data):
    return web_jobs.remember_details(sys.modules[__name__], d, data)


def journal_query_view(jid):
    """把一本刊的规则集摊平成查询页的分区视图。"""
    return web_query.journal_query_view(sys.modules[__name__], jid)


def attachment(path, display_name, fallback, mimetype):
    """附件下载：中文名走 RFC 5987，同时给一个可读的 ASCII 兜底名。"""
    resp = send_file(path, as_attachment=True, download_name=fallback, mimetype=mimetype)
    resp.headers["Content-Disposition"] = (
        f'attachment; filename="{fallback}"; '
        f"filename*=UTF-8''{quote(display_name)}")
    return resp


_this_mod = sys.modules[__name__]
web_settings.register(app, _this_mod)
web_journals.register(app, _this_mod)
web_query.register(app, _this_mod)
web_jobs.register(app, _this_mod)


# ---------------------------------------------------------------- 错误页

@app.errorhandler(404)
def not_found(e):
    return render_template("error.html", code="404", title="页面不存在",
                           hint="链接可能已经过期。转换结果默认只在本机保留 24 小时。"), 404


@app.errorhandler(413)
def too_large(e):
    return render_template("error.html", code="413", title="文件超过 80 MB",
                           hint="请压缩稿件中的图片，或删掉附录里的大图后重新上传。"), 413


@app.errorhandler(500)
def server_error(e):
    return render_template("error.html", code="500", title="软件内部错误",
                           hint="转换过程出错，稿件没有被修改。请回到工作台重试。"), 500


# 日志、端口探测、后台脱离启动与生命周期钩子已拆至 tools/web_lifecycle.py，
# 这里保留同名薄封装以维持 desktop.py 与测试 monkeypatch 契约。

def setup_logging(name="server.log"):
    return web_lifecycle.setup_logging(app, data_root, name=name)


def launch_detached(port, no_browser):
    return web_lifecycle.launch_detached(Path(__file__), ROOT, port, no_browser)


def port_in_use(port=5000):
    return web_lifecycle.port_in_use(port)


def install_lifecycle_hooks(log):
    return web_lifecycle.install_lifecycle_hooks(log, data_root)


def init_app(install_hooks=True, log_name="server.log"):
    """引擎初始化的唯一入口：建目录、清过期任务、装日志、装生命周期钩子。

    服务模式 main() 与桌面壳 desktop.engine() 共用这一份——壳曾把前三步
    抄过去、漏掉 install_lifecycle_hooks：faulthandler/crash.log/atexit/
    心跳全没装，壳进程（pythonnet/WebView2 COM、WSGI、编排 Office 的线程
    池同住一屋）原生崩了只剩 pythonw 静默消失，无从取证。

    注意：信号处理只有主线程装得上（其他线程 ValueError，被钩子自己吞掉）；
    壳的引擎引导跑在后台线程里，装的是 faulthandler/atexit/心跳三样，这
    三样已覆盖壳形态最想要的崩溃取证。
    """
    WORK.mkdir(parents=True, exist_ok=True)
    sweep()
    log = setup_logging(log_name)
    if install_hooks:
        install_lifecycle_hooks(log)
    return log


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="格式工坊 · 本地服务")
    ap.add_argument("--port", type=int, default=int(os.environ.get("PAPER_PORT", "5000")),
                    help="监听端口，默认 5000，也可用环境变量 PAPER_PORT 指定")
    ap.add_argument("--no-browser", action="store_true", help="启动后不自动打开浏览器")
    ap.add_argument("--detach", action="store_true",
                    help="以脱离控制台的方式在后台启动（关掉窗口也不会停）")
    args = ap.parse_args()

    url = f"http://127.0.0.1:{args.port}"

    if args.detach:
        if port_in_use(args.port):
            print(f"服务已经在运行：{url}")
            raise SystemExit(0)
        launch_detached(args.port, args.no_browser)
        for _ in range(20):                     # 最多等 10 秒确认端口起来
            time.sleep(0.5)
            if port_in_use(args.port):
                print(f"已在后台启动，窗口可以关闭：{url}")
                raise SystemExit(0)
        print(f"后台启动失败：端口没有起来，请查看 {data_root() / 'outputs' / 'server.log'}")
        raise SystemExit(1)

    if port_in_use(args.port):
        print(f"端口 {args.port} 已被占用：已经有一个实例在跑。")
        print(f"直接打开 {url} 即可；要重启就先运行 停止.bat，再运行 启动.bat。")
        raise SystemExit(1)

    log = init_app()
    log_path = data_root() / "outputs" / "server.log"
    app.logger.info(f"服务启动 {url} pid={os.getpid()} 日志={log_path.name}")
    print("格式工坊 · 本地服务已启动 → " + url)
    print(f"日志文件：{log_path}（超过 1 MB 自动轮转）")
    print("关闭这个窗口即可停止服务；或在浏览器里按 Ctrl+C。")
    if not args.no_browser:
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=args.port, debug=False, threaded=True,
            use_reloader=False)
