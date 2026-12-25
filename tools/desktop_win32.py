"""桌面壳 Win32 窗口控制、单实例互斥量与窗口几何记忆。

从 desktop.py 拆出，集中管理全部 ctypes / Win32 API 交互（DWM 标题栏融色、
FindWindowW 聚焦、CreateMutexW 单实例互斥量、工作区钳制、窗口几何读写）；
desktop.py 保留同名薄封装与再导出，保证现有测试与 monkeypatch 100% 兼容。
"""

import contextlib
import json
import os
import time


def tint_title_bar(hwnd, timeout=5.0):
    """把系统标题栏刷成页面顶栏色（DWMWA_CAPTION_COLOR，Win10 1806+/11）。

    为什么不 frameless 自绘：拖动、双击最大化、Win+方向键、窗口阴影、系统
    动画全是系统白送的，自绘要逐个兜回来。DWM 刷色零交互代价——只是把那条
    灰黑系统栏换成与页面同源的底色，视觉上「融」进网页顶栏。

    颜色取 base.html :root 的 --surface(#fff) 与 --ink(#18332e)：标题栏白底、
    墨绿字，与顶栏浑然一体。Windows 老于 1806 时 DWM 调用静默无效，不影响
    启动（那台机器看到原色标题栏，仅此而已）。
    """
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            import ctypes
            user32 = ctypes.windll.user32
            # 窗口刚创建时句柄有效但 DWM 属性可能不生效，重试几次
            if not user32.IsWindow(hwnd):
                time.sleep(0.2)
                continue

            def color_int(rgb_hex):
                r, g, b = (int(rgb_hex[i:i + 2], 16) for i in (1, 3, 5))
                return r | (g << 8) | (b << 16)     # COLORREF 是 0x00BBGGRR

            surface = color_int("#ffffff")          # --surface
            ink = color_int("#18332e")              # --ink
            dwm = ctypes.windll.dwmapi.DwmSetWindowAttribute
            for attr, val in ((35, surface),       # DWMWA_CAPTION_COLOR
                              (36, ink),           # DWMWA_TEXT_COLOR
                              (34, surface)):      # DWMWA_BORDER_COLOR
                dwm(int(hwnd), attr, ctypes.byref(ctypes.c_int(val)), 4)
            return True
        except Exception:            # noqa: BLE001
            time.sleep(0.2)
    return False


def _find_window(title):
    """FindWindowW 按标题精确找顶层窗口，找到返回 True。"""
    import ctypes
    return bool(ctypes.windll.user32.FindWindowW(None, title))


def focus_existing(title):
    """已有本版壳窗口就带到前台并返回 True——exe 连点两下不该开两个窗。

    用窗口标题精确匹配（FindWindowW），不查进程/端口：同目录两个版本
    可能同时在跑，只有标题能区分是谁的窗口。
    """
    if os.name != "nt":
        return False
    import ctypes
    hwnd = ctypes.windll.user32.FindWindowW(None, title)
    if not hwnd:
        return False
    user32 = ctypes.windll.user32
    user32.ShowWindow(hwnd, 9)          # SW_RESTORE：最小化时还原
    user32.SetForegroundWindow(hwnd)
    return True


def claim_single_instance(title, name=None, find_window_fn=None):
    """命名互斥量做单实例闸：新建成功返回 True，已存在返回 False。

    标题查询挡不住竞态：FindWindowW 发生在原生窗口创建之前（要等
    webview.start），连点两下两个进程都查不到对方窗口就都继续跑。互斥量
    创建即判定，没有竞态窗口；句柄不关，进程存活期由内核持有，退出（含
    os._exit）即释放，不会留下死锁。name 参数给测试传专名验证机制，不碰
    真名。互斥量建不出来（权限等罕见情形，last error 不是 0/183）退回
    标题检查：宁可有旧竞态，也不把第二个实例挡在门外还聚焦不到旧窗。
    """
    if os.name != "nt":
        return True                     # 非 Windows 没有互斥量，标题检查兜底
    import ctypes
    ERROR_ALREADY_EXISTS = 183
    mutex_name = name or ("Local\\" + title)
    ctypes.windll.kernel32.CreateMutexW(None, False, mutex_name)
    err = ctypes.GetLastError()
    if err == 0:
        return True                     # 新建：本进程是第一个实例
    if err == ERROR_ALREADY_EXISTS:
        return False                    # 同名互斥量已在：另一个实例在跑
    finder = find_window_fn or _find_window
    return not finder(title)


def load_window_state(cfg_path):
    """只记尺寸，不记位置：位置每次交给 Windows 居中级联（SHELLPOS）。

    「记住位置」在小屏单屏机上弊大于利——恢复出来的旧位置永远不如居中
    舒服，还出过「副屏拔掉后窗口落在屏幕外」的事故；越界校验放行的合法
    旧位置照样贴角落。Windows 的级联规则自己会把连续打开的窗口排得整
    整齐齐，比记忆可靠。
    """
    with contextlib.suppress(Exception):
        d = json.loads(cfg_path.read_text(encoding="utf-8"))
        w, h = int(d.get("w", 0)), int(d.get("h", 0))
        if 500 <= w <= 8000 and 400 <= h <= 4000:
            return {"w": w, "h": h, "maximized": bool(d.get("maximized"))}
    return {}


def fit_to_work_area(w, h):
    """窗口尺寸钳制到主屏工作区：默认 1280x860 在 1280x800 的屏上底/右被
    裁掉；来自更大屏幕的记忆尺寸（拔副屏、换分辨率）同样越界。
    工作区不含任务栏；留 32px 余量是给 Windows 居中级联的——贴满工作区的
    窗口被级联一推就出屏。取不到工作区（SPI 失败/异常）按原值放行，宁可
    维持旧行为也不瞎猜。实际生效尺寸还受 min_size 托底，这里不必复刻。
    """
    if os.name != "nt":
        return w, h
    try:
        import ctypes
        from ctypes import wintypes

        rect = wintypes.RECT()
        # SPI_GETWORKAREA：主屏工作区。开窗不传 x/y、由系统居中级联，
        # 窗口落在主屏，主屏工作区就是唯一需要迁就的参照。
        ok = ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)
        work_w = int(rect.right) - int(rect.left)
        work_h = int(rect.bottom) - int(rect.top)
        if not ok or work_w <= 0 or work_h <= 0:
            return w, h
        return max(1, min(int(w), work_w - 32)), max(1, min(int(h), work_h - 32))
    except Exception:                    # noqa: BLE001
        return w, h


def current_geometry(window):
    """closing 时刻的窗口几何：宽高趁窗口活着取，最大化用 IsZoomed 实测。

    pywebview 6.2.1 的 winforms on_close 先 del BrowserView.instances[uid]
    再 set closed——在 closed/reap 里读 window.width 是对已销毁实例实时
    解包 get_size 的 None，必抛 TypeError；而 maximized 是构造参数
    不是实时状态，存它只会记到启动值，改从原生窗口的 IsZoomed 取。
    """
    try:
        w, h = int(window.width), int(window.height)
    except Exception:                    # noqa: BLE001
        return None
    maximized = False
    if os.name == "nt":
        with contextlib.suppress(Exception):
            import ctypes
            native = getattr(window, "native", None)
            hwnd = int(native.Handle.ToInt64()) if native is not None else 0
            if hwnd:
                maximized = bool(ctypes.windll.user32.IsZoomed(hwnd))
    return {"w": w, "h": h, "maximized": maximized}


def save_window_state(window, cfg_path, log_fn, geometry_fn=None):
    """窗口尺寸记忆原子落盘；成功返回 True，销毁或失败返回 False。"""
    geo = (geometry_fn or current_geometry)(window)
    if geo is None:
        log_fn("save_window_state：窗口已销毁，宽高取不到，几何不保存"
               "（几何保存应挂在 closing 上）")
        return False
    try:
        import atomic_io
        atomic_io.write_text(cfg_path, json.dumps(geo, ensure_ascii=False))
        return True
    except Exception as e:               # noqa: BLE001
        log_fn(f"save_window_state failed: {e!r}")
        return False
