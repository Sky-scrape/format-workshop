"""软件版本号的唯一读取口：从 app.py 源码正则解析 APP_VERSION。

真源是 app.py 的 APP_VERSION 常量（状态栏/帮助弹窗经 context_processor
直接用它）。构建脚本要同一份号，但不为取版本 import 整个 app——build 跑在
构建机的解释器上，app.py 的依赖（flask、python-docx 等）未必装着，import
会当场炸；正则解析源码一行就够。
"""

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def app_version(root=ROOT):
    """读 app.py 源码里的 APP_VERSION 常量；找不到就当场失败，不猜。"""
    src = (Path(root) / "app.py").read_text(encoding="utf-8")
    m = re.search(r'^APP_VERSION\s*=\s*"([^"]+)"', src, re.M)
    if not m:
        raise SystemExit("app.py 里找不到 APP_VERSION 常量（版本真源）")
    return m.group(1)
