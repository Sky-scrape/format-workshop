"""Web 服务与桌面壳共用的日志、端口探测、后台脱离启动与生命周期钩子。

从 app.py 拆出，使 Web 入口聚焦路由编排；app.py 保留同名薄封装以兼容
现有调用方（desktop.py）与测试中的 monkeypatch 锚点。
"""

from __future__ import annotations

import atexit
import faulthandler
import logging
import os
import signal
import socket
import subprocess
import sys
import threading
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path

_KEEP = []          # 持有文件句柄，防止 faulthandler 写入目标被回收
_HOOKS_INSTALLED = False
_HOOKS_LOCK = threading.Lock()


def setup_logging(flask_app, data_root_fn, name="server.log"):
    """请求与异常同时写一份到 outputs/<name>：后台窗口被关掉也能回溯。

    name 分流：server.log 归监听端口的浏览器服务模式，桌面壳写
    desktop.log——两个进程各持一个 RotatingFileHandler 写同一文件时，
    轮转 rename 在 Windows 上会互相踩（WinError 32）。
    """
    path = data_root_fn() / "outputs" / name
    path.parent.mkdir(parents=True, exist_ok=True)
    resolved = str(path.resolve())
    for existing in flask_app.logger.handlers:
        if getattr(existing, "baseFilename", None) == resolved:
            return flask_app.logger
    handler = RotatingFileHandler(
        path, maxBytes=1_000_000, backupCount=3, encoding="utf-8"
    )
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    handler.setLevel(logging.INFO)
    flask_app.logger.addHandler(handler)
    flask_app.logger.setLevel(logging.INFO)
    # werkzeug 打请求行、未捕获异常也从这里过一遍，进程被强杀后仍能回溯最后做了什么
    wz = logging.getLogger("werkzeug")
    if all(getattr(h, "baseFilename", None) != resolved for h in wz.handlers):
        wz.addHandler(handler)
    wz.setLevel(logging.INFO)
    # 返回 logger 本身：调用方拿它去记心跳与退出事件。返回路径会让
    # 「log.info(...)」报 AttributeError，心跳线程直接死掉且不显眼。
    return flask_app.logger


def launch_detached(app_file, root_dir, port, no_browser):
    """把服务交给一个完全不依附控制台的进程，然后本进程立刻返回。

    关键在 DETACHED_PROCESS：只换成 pythonw 还不够——从 cmd 里 start 出来的进程
    仍然继承了那个控制台，窗口一关就会收到 CTRL_CLOSE_EVENT 被一起结束。
    这也是“点完脚本、页面却拒绝连接”的真正原因。
    """
    exe = Path(sys.executable)
    pyw = exe.with_name("pythonw.exe")
    target = str(pyw if pyw.exists() else exe)
    cmd = [target, str(Path(app_file).resolve())]
    if port != 5000:
        cmd += ["--port", str(port)]
    if no_browser:
        cmd += ["--no-browser"]

    kwargs = {}
    if os.name == "nt":
        DETACHED_PROCESS = 0x00000008
        CREATE_NEW_PROCESS_GROUP = 0x00000200
        kwargs["creationflags"] = DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
    else:
        kwargs["start_new_session"] = True
    subprocess.Popen(
        cmd,
        cwd=str(root_dir),
        close_fds=True,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        **kwargs,
    )


def port_in_use(port=5000):
    """Windows 的 SO_REUSEADDR 允许两个进程同时绑同一端口，请求会被随机分到新旧代码，
    表现成"改了不生效"。启动前先探一下，宁愿拒绝启动也不要跑出两个实例。"""
    with socket.socket() as s:
        s.settimeout(0.4)
        return s.connect_ex(("127.0.0.1", port)) == 0


def install_lifecycle_hooks(log, data_root_fn):
    """让"进程为什么消失"留下证据。

    服务被外部 taskkill 或被作业对象回收时不会抛异常，日志只会停在一半，事后无法
    区分"自己退出""收到信号""被强杀"。这里装三样东西：
      1. faulthandler —— 原生崩溃（栈溢出、段错误）也能写出 C 层堆栈
      2. atexit + 信号处理 —— 正常退出与收到终止信号各留一行
      3. 心跳线程 —— 每 30 秒记一行，事后能确定它最后活到哪一秒
    """
    global _HOOKS_INSTALLED
    with _HOOKS_LOCK:
        if _HOOKS_INSTALLED:
            return
        _HOOKS_INSTALLED = True

    crash = data_root_fn() / "outputs" / "crash.log"
    crash.parent.mkdir(parents=True, exist_ok=True)
    # 必须持有文件引用，否则被 GC 后 faulthandler 写不进去
    fh = crash.open("a", encoding="utf-8", buffering=1)
    _KEEP.append(fh)
    faulthandler.enable(file=fh, all_threads=True)

    atexit.register(lambda: log.info("进程正常退出 pid=%s", os.getpid()))

    def on_signal(signum, _frame):
        log.info("收到终止信号 %s，进程即将退出 pid=%s", signum, os.getpid())
        raise SystemExit(0)

    for name in ("SIGTERM", "SIGINT", "SIGBREAK", "SIGHUP"):
        sig = getattr(signal, name, None)
        if sig is not None:
            try:
                signal.signal(sig, on_signal)
            except (ValueError, OSError):
                pass

    def beat():
        while True:
            time.sleep(30)
            log.info("心跳 pid=%s", os.getpid())

    threading.Thread(target=beat, daemon=True).start()
