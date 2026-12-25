"""核心排版流水线的进程内 CLI 调度器。

替代 app.run() 中对 tools/*.py 的反复 subprocess.run 冷启动：同一批核心脚本
（解析、合规体检、版式体检、补录注入、渲染、匿名化、审计渲染）直接在当前
Python 进程内调用各自的 main()，免去 Windows 上每次 0.8–1.5s 的解释器冷启
与 python-docx/lxml 重复导入开销，同时 100% 保持 CLI 参数、stdout/stderr
与退出码契约一致。

线程安全：由于 redirect_stdout / redirect_stderr 与 sys.argv 是进程级状态，
进程内调用通过模块级 _EXEC_LOCK 串行保护；单次调用毫秒级完成，且外部依然
受 app.job_lock 任务锁保护。设置环境变量 PAPER_FORCE_SUBPROCESS=1 可强制
回退到子进程模式（便于排障与对照测试）。
"""

from __future__ import annotations

import contextlib
import importlib
import io
import os
import sys
import threading
import traceback
from pathlib import Path

_TOOLS_DIR = Path(__file__).resolve().parent
_EXEC_LOCK = threading.Lock()

# 允许进程内直接调度的核心热路径脚本：文件名 -> 模块名
SUPPORTED_SCRIPTS = {
    "parse_docx.py": "parse_docx",
    "compliance_report.py": "compliance_report",
    "preflight.py": "preflight",
    "apply_details.py": "apply_details",
    "render_from_ir.py": "render_from_ir",
    "anonymize.py": "anonymize",
    "render_audit.py": "render_audit",
}


def resolve_module_name(script_arg) -> str | None:
    """若 args[0] 指向受支持的 tools/*.py 脚本，返回对应模块名，否则返回 None。"""
    if not script_arg:
        return None
    raw = str(script_arg).replace("\\", "/")
    p = Path(raw)
    name = p.name
    if name not in SUPPORTED_SCRIPTS:
        return None
    if raw.startswith("tools/") or p.resolve().parent == _TOOLS_DIR:
        return SUPPORTED_SCRIPTS[name]
    return None


def can_run(args) -> bool:
    """判断本次调用是否可走进程内执行。"""
    if not args or os.environ.get("PAPER_FORCE_SUBPROCESS") == "1":
        return False
    return resolve_module_name(args[0]) is not None


def run_inproc(args) -> tuple[int, str, str]:
    """在当前进程内执行 tools/<script>.py 的 main()，返回 (returncode, stdout, stderr)。"""
    str_args = [str(a) for a in args]
    mod_name = resolve_module_name(str_args[0])
    if not mod_name:
        raise ValueError(f"unsupported in-process script: {str_args[0]}")

    if str(_TOOLS_DIR) not in sys.path:
        sys.path.insert(0, str(_TOOLS_DIR))
    mod = importlib.import_module(mod_name)
    main_fn = getattr(mod, "main", None)
    if not callable(main_fn):
        raise RuntimeError(f"module {mod_name} has no callable main()")

    out_buf = io.StringIO()
    err_buf = io.StringIO()
    rc = 0
    with _EXEC_LOCK:
        old_argv = sys.argv
        try:
            sys.argv = str_args
            with contextlib.redirect_stdout(out_buf), contextlib.redirect_stderr(err_buf):
                try:
                    ret = main_fn()
                    if isinstance(ret, int) and ret != 0:
                        rc = ret
                except SystemExit as exc:
                    code = exc.code
                    if code is None:
                        rc = 0
                    elif isinstance(code, int):
                        rc = code
                    else:
                        err_buf.write(str(code) + "\n")
                        rc = 1
                except Exception:  # noqa: BLE001
                    err_buf.write(traceback.format_exc())
                    rc = 1
        finally:
            sys.argv = old_argv

    return rc, out_buf.getvalue(), err_buf.getvalue()
