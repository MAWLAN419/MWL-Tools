# -*- coding: utf-8 -*-
"""MWL工具 · 画线模式 —— 滚轮走 WPS 原生：滚轮上下 / Shift 左右 / Ctrl 原生缩放

原来是一个独立小工具（ppt_wheel.py），现在收进 MWL工具的顶栏，做成一个
可开关的模式：点一下开，再点一下关。

    滚轮                原生上下移动（放行给 WPS；版式里的边界桩撑大范围，不容易翻页）
    Ctrl + 滚轮         放行，走演示软件原生的粗调缩放
    Shift + 滚轮        放行，左右平移视图
    中键按住 / Alt + 滚轮  原生上下移动（旧手势保留）

  1.7.10 起：滚轮事件全部放行给 WPS 原生处理，不再吞掉、不再用 COM 改 Zoom。
  为了不让原生上下滚动一碰页边就翻页，驱动线程在**当前页的版式**里临时放
  4 个离页边 4000pt 的透明小图形（见 line_bounds.py）撑大滚动范围；关画线模式时删除。
  裸滚轮 / Shift / 中键 / Alt 滚动时 note_pan() 还让驱动线程钉住页码做兜底。

  为什么不拿空格当平移键：在 WPS 里按空格会触发打字/进文本编辑，而鼠标钩子
  管不了键盘 —— 那个副作用消不掉，所以换成中键/Alt。

以下是早期“吞滚轮 + COM 改 Zoom”方案的实测记录（1.7.10 已不走这条路，留作背景）：

  装 WH_MOUSE_LL 低级鼠标钩子，在 PowerPoint / WPS 演示是前台窗口时
  把滚轮事件吞掉，只把滚轮量累加起来；另一条线程用 COM 直接写
  ActiveWindow.View.Zoom，完成真正的缩放。

  为什么不是"吞掉再注入 Ctrl+滚轮"（最初的做法，在 WPS 上根本不行）：
    实测 WPS 演示的滚轮走 RawInput（硬件输入栈）。mouse_event 注入的
    滚轮它完全无视 —— 带 Ctrl、Ctrl 按住 0.4 秒、连滚 10 格，Zoom 一格
    都不动；连"注入裸滚轮"都不翻页。也就是说注入回去的事件被丢掉了。
    反过来，直接赋值 View.Zoom 是立刻生效的（66% -> 99%）。
    所以缩放必须走 COM，不能指望注入。

  为什么还要锁页：正因为 WPS 用 RawInput，低级钩子返回 1 也拦不住它
  自己滚动/翻页。所以每次改完 Zoom 后的 PAGE_LOCK_SECS 秒内盯一下页码，
  被翻走就 GotoSlide 拉回来。

  平移是怎么做的（以及为什么不能更"手形"）：
    WPS 演示的幻灯片视图是自绘的 mdiClass 子窗口 —— 它不吃注入的中键/
    滚轮消息（滚轮走 RawInput 硬件输入栈），对象模型里没有 ScrollX /
    ScrollY、SmallScroll / LargeScroll 这类平移接口，连标准滚动条控件
    都没有。实测「注入中键」「PostMessage 滚轮」「SendMessage 滚轮」三条
    路全部无效。所以"程序替用户平移画面"做不到。

    能做的是反过来：**把物理滚轮放行**，让 WPS 自己滚（它本来就会滚动视图，
    只是滚到页边会翻页），同时驱动线程把页码钉住，一旦滚翻就 GotoSlide 拉回。
    于是"滚轮 = 平移"，只是滚到页边会顶住。这就是中键/Alt + 滚轮的行为。

  COM 连不上时（没装 pywin32 / 演示没开着）自动降级回注入方案。

窗口识别：
  WPS 演示 12.x 主框架类名是 PP12FrameClass（不是 PP11WINDOW），
  所以这里按「PP 开头 + FrameClass/WINDOW 结尾」宽松匹配，并且看的是
  顶层窗口的类名（双击进文本框时前台是子窗口，只看它会漏）。

与独立版的差别（为了嵌进 GUI）：
  * 不起自己的主循环，改由 start() / stop() 控制
  * 钩子和它需要的那个消息泵跑在独立线程里，不碰 Qt 的事件循环
  * 不注册全局热键 —— Ctrl+Alt+Z 在本程序里已经是「撤销 WPS 排版」，
    开关只走界面按钮，避免抢键

依赖：只用标准库 ctypes。
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import os
import queue
import threading
import time

u = ctypes.WinDLL("user32", use_last_error=True)
k = ctypes.WinDLL("kernel32", use_last_error=True)

# ==================== 可调参数 ====================
# 滚一格（delta=120）缩放多少个百分点。WPS 原生的 Ctrl+滚轮是一档一档跳
# （50->66->75->100），很粗；这里用 4% 一档，细得多。
ZOOM_PCT_STEP = 4.0
ZOOM_MIN = 8
ZOOM_MAX = 400

# 缩放后锁住页码多久（秒）。WPS 的滚轮走 RawInput，低级钩子拦不住，
# 滚多了它照样会翻页，所以设完 Zoom 后在这段时间里盯着页码，被翻走就拉回来。
PAGE_LOCK_SECS = 0.6

# 平移（把滚轮放行给 WPS 自己滚）时，页码要钉住多久（秒）。
# 比 PAGE_LOCK_SECS 长一点：平移是连续动作，滚到页边那一下最容易翻页。
PAN_HOLD_SECS = 1.2

# ==================== 常量 ====================
WH_MOUSE_LL = 14
WM_MOUSEWHEEL = 0x020A
WM_QUIT = 0x0012
PM_NOREMOVE = 0x0000

VK_SHIFT = 0x10
VK_CONTROL = 0x11
VK_MENU = 0x12
VK_SPACE = 0x20
VK_MBUTTON = 0x04

KEYEVENTF_KEYUP = 0x0002
MOUSEEVENTF_WHEEL = 0x0800

LLMHF_INJECTED = 0x0001
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

# 自己注入的事件带这个标记，钩子见到就放行。
# 用标记而不是统查 LLMHF_INJECTED，是为了能兼容别的工具（AHK 之类）发的输入。
MAGIC = 0x50505748
# ML_LINE_TEST=1 时，把外部注入也当真实输入处理，方便自动化验证
ALLOW_INJECTED = os.environ.get("ML_LINE_TEST") == "1"


# ==================== 函数原型（64 位下必须声明，否则句柄被截断）============
HOOKPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, ctypes.c_int, wt.WPARAM, wt.LPARAM)

u.SetWindowsHookExW.restype = ctypes.c_void_p
u.SetWindowsHookExW.argtypes = [ctypes.c_int, HOOKPROC, ctypes.c_void_p, wt.DWORD]
u.UnhookWindowsHookEx.argtypes = [ctypes.c_void_p]
u.CallNextHookEx.restype = ctypes.c_ssize_t
u.CallNextHookEx.argtypes = [ctypes.c_void_p, ctypes.c_int, wt.WPARAM, wt.LPARAM]
u.GetForegroundWindow.restype = ctypes.c_void_p
u.GetWindowThreadProcessId.argtypes = [ctypes.c_void_p, ctypes.POINTER(wt.DWORD)]
u.GetAsyncKeyState.restype = ctypes.c_short
u.GetAsyncKeyState.argtypes = [ctypes.c_int]
u.GetClassNameW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_int]
u.GetAncestor.restype = ctypes.c_void_p
u.GetAncestor.argtypes = [ctypes.c_void_p, wt.UINT]
u.mouse_event.argtypes = [wt.DWORD, wt.DWORD, wt.DWORD, wt.DWORD, ctypes.c_void_p]
u.keybd_event.argtypes = [wt.BYTE, wt.BYTE, wt.DWORD, ctypes.c_void_p]
u.PostThreadMessageW.restype = wt.BOOL
u.PostThreadMessageW.argtypes = [wt.DWORD, wt.UINT, wt.WPARAM, wt.LPARAM]
u.GetMessageW.argtypes = [ctypes.POINTER(wt.MSG), ctypes.c_void_p, wt.UINT, wt.UINT]
u.PeekMessageW.argtypes = [ctypes.POINTER(wt.MSG), ctypes.c_void_p,
                           wt.UINT, wt.UINT, wt.UINT]

k.GetModuleHandleW.restype = ctypes.c_void_p
k.GetModuleHandleW.argtypes = [ctypes.c_wchar_p]
k.GetCurrentThreadId.restype = wt.DWORD
k.CreateMutexW.restype = ctypes.c_void_p
k.CreateMutexW.argtypes = [ctypes.c_void_p, wt.BOOL, ctypes.c_wchar_p]
k.OpenProcess.restype = ctypes.c_void_p
k.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
k.CloseHandle.argtypes = [ctypes.c_void_p]
k.QueryFullProcessImageNameW.argtypes = [
    ctypes.c_void_p, wt.DWORD, ctypes.c_wchar_p, ctypes.POINTER(wt.DWORD)]

ERROR_ALREADY_EXISTS = 183

# 画线模式全局只能有一个：桌面窗口和 WPS 后台服务是两个进程，各装一个
# 低级鼠标钩子的话，滚轮会被改写两次，缩放直接翻倍。
_MUTEX_NAME = "Global\\MLToolsLineMode"
_mutex = {"h": None}


def _acquire_mutex() -> bool:
    if _mutex["h"]:
        return True
    h = k.CreateMutexW(None, False, _MUTEX_NAME)
    if not h:
        return True                    # 拿不到互斥体就别拦着用户用
    if ctypes.get_last_error() == ERROR_ALREADY_EXISTS:
        k.CloseHandle(h)
        return False
    _mutex["h"] = h
    return True


def _release_mutex() -> None:
    h = _mutex["h"]
    if h:
        _mutex["h"] = None
        try:
            k.CloseHandle(h)
        except Exception:
            pass


# ==================== 前台进程判断 ====================
class _Fg(object):
    ok = False
    at = 0.0


# 只有幻灯片的「主编辑窗口」才接管滚轮。
# 弹出对话框（字体、页面设置…）或放映时，前台窗口类名不是这些，
# 这时必须放行，否则在对话框里滚不动列表。
#
# 注意：WPS 演示 12.x 的主框架类名是 PP12FrameClass，不是 PP11WINDOW；
# 这里改成「PP 开头 + FrameClass/WINDOW 结尾」的宽松匹配，换版本不用再改。
PPT_PROCS = ("powerpnt.exe", "wpp.exe", "wps.exe")
GA_ROOT = 2


def _is_ppt_class(cls: str) -> bool:
    if not cls:
        return False
    c = cls.lower()
    if c in ("opusapp", "pptframeclass"):
        return True
    return c.startswith("pp") and (c.endswith("frameclass") or c.endswith("window"))


def _is_dialog_class(cls: str) -> bool:
    """WPS / PowerPoint 的对话框：这类窗口里滚轮必须放行，不然列表滚不动。"""
    if not cls:
        return True
    c = cls.lower()
    return c.startswith("#") or "sdm" in c or c in ("32770",)


def _proc_name(pid):
    h = k.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(300)
        n = wt.DWORD(300)
        if k.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)):
            return buf.value.rsplit("\\", 1)[-1].lower()
        return ""
    finally:
        k.CloseHandle(h)


def is_slidedeck():
    """前台是不是 PowerPoint / WPS 演示的主编辑窗口。带 200ms 缓存，
    钩子里不能做太多活。

    判断顺序：进程名先过关，再看顶层窗口类名。用顶层窗口（GA_ROOT）而不是
    前台窗口本身 —— 双击进文本框编辑时前台会变成子窗口，只看它就会漏。
    """
    now = time.time()
    if now - _Fg.at < 0.2:
        return _Fg.ok
    hwnd = u.GetForegroundWindow()
    ok = False
    if hwnd:
        pid = wt.DWORD(0)
        u.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        name = _proc_name(pid.value)
        if name in PPT_PROCS:
            root = u.GetAncestor(hwnd, GA_ROOT) or hwnd
            cls = ctypes.create_unicode_buffer(120)
            u.GetClassNameW(root, cls, 120)
            if _is_ppt_class(cls.value):
                ok = True
            elif name in ("wpp.exe", "wps.exe") and not _is_dialog_class(cls.value):
                # WPS 换版本可能又换类名（12.x 是 PP12FrameClass）。只要不是
                # 对话框，就认为在主编辑界面里，避免"升级后突然失效"。
                ok = True
    _Fg.ok = ok
    _Fg.at = now
    return ok


# ==================== 注入线程 ====================
# 钩子回调里绝不能做耗时操作，否则整个系统的鼠标都会卡。
# 所以钩子只负责"吞掉 + 丢进队列"，真正的注入由这条线程慢慢做。
_q = queue.Queue(maxsize=256)
_injector_lock = threading.Lock()
_injector_thread = None

# 滚轮累计量。钩子只往这里加数，由缩放驱动线程取走并真正去改 Zoom。
_zoom = {"acc": 0, "lock": threading.Lock()}

# "正在平移"的心跳：钩子把滚轮放行给 WPS 自己滚时打一个时间戳，
# 驱动线程看到它还热着，就把页码钉住（滚到页边想翻页时拉回来）。
# 钩子里不能碰 COM，所以这里只放一个 float。
_pan = {"tick": 0.0}


def _add_zoom(delta):
    with _zoom["lock"]:
        _zoom["acc"] += delta


def take_zoom():
    """取走累计的滚轮量并清零。没有就返回 0。"""
    with _zoom["lock"]:
        v = _zoom["acc"]
        _zoom["acc"] = 0
        return v


def reset_zoom():
    with _zoom["lock"]:
        _zoom["acc"] = 0


def note_pan():
    """钩子调用：告诉驱动线程"用户正在用原生滚动平移"。"""
    _pan["tick"] = time.time()


def _injector():
    while True:
        item = _q.get()
        if item is None:
            return
        kind, n, delta = item
        try:
            if kind == "zoom":
                # 连续缩放时只按一次 Ctrl，减少键盘注入次数
                u.keybd_event(VK_CONTROL, 0, 0, None)
                time.sleep(0.008)
                for _ in range(n):
                    u.mouse_event(MOUSEEVENTF_WHEEL, 0, 0, delta & 0xFFFFFFFF,
                                  ctypes.c_void_p(MAGIC))
                    time.sleep(0.006)
                time.sleep(0.008)
                u.keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, None)
        except Exception:
            pass


def _ensure_injector():
    """注入线程只起一次，之后整个进程共用。"""
    global _injector_thread
    with _injector_lock:
        if _injector_thread is None or not _injector_thread.is_alive():
            _injector_thread = threading.Thread(target=_injector,
                                                name="ml-line-injector",
                                                daemon=True)
            _injector_thread.start()


def _push(kind, n, delta):
    if n <= 0:
        return
    try:
        _q.put_nowait((kind, n, delta))
    except queue.Full:
        pass


# ==================== 缩放驱动 ====================
class _ZoomDriver(object):
    """把"滚轮累计量"变成真实的缩放。

    **为什么不注入 Ctrl+滚轮**：实测 WPS 演示的滚轮走 RawInput（硬件输入栈），
    mouse_event 注入的滚轮事件它完全无视 —— 带不带 Ctrl、Ctrl 按住 0.4 秒都一样，
    Zoom 一格都不动。所以"吞掉滚轮再注入回去"这条路在 WPS 上根本走不通。

    **现在走 COM**：直接写 ActiveWindow.View.Zoom.Percentage。
    实测 66% -> 99% 立刻生效，跟滚轮完全无关，所以一定能用。

    顺带解决翻页：WPS 的 RawInput 滚轮钩子拦不住，滚多了它自己会翻页，
    于是每次改完 Zoom 后的 PAGE_LOCK_SECS 秒内盯着页码，被翻走就 GotoSlide 拉回来。

    COM 用不了时（没装 pywin32 / 连不上）降级成原来的注入方案，
    对 PowerPoint 桌面版通常还是有效的。
    """

    PROGIDS = ("KWPP.Application", "Kwpp.Application", "PowerPoint.Application")

    def __init__(self):
        self._stop = threading.Event()
        self._th = None
        self._app = None
        self._backend = ""        # "com" / "inject" / ""
        self._retry_at = 0.0
        self._lock_page = 0
        self._lock_until = 0.0
        self._last_err = ""
        self._warm = threading.Event()       # 要求先连一次（避免第一格滚轮白吞）
        self._warm_done = threading.Event()
        self._last_page = 0                   # 最近看到的页码（平移开始时用它钉页）
        self._tick = 0
        self._bounds_active = False           # 画线模式开着时：给当前页版式加 4 个远处边界桩
        self._bounds_page = None              # 已经加过桩的页码（只在切页时补加，绝不每拍 ensure）

    # ---------------------------------------------------------------- 生命周期
    def start(self):
        if self._th is not None and self._th.is_alive():
            return
        self._stop.clear()
        self._warm.clear()
        self._warm_done.clear()
        self._th = threading.Thread(target=self._loop, name="ml-zoom",
                                    daemon=True)
        self._th.start()

    def warmup(self, timeout: float = 1.5) -> bool:
        """立刻连一次 WPS，把"能不能真的缩放"在装钩子之前先弄清楚。

        不做这一步的话，第一格滚轮会被吞掉、而驱动线程 30ms 后才去连 COM；
        连不上时（WPS 没开）用户的滚轮就那么白白不动一下。
        """
        self._warm.set()
        self._warm_done.wait(timeout)
        return self.can_apply()

    def can_apply(self) -> bool:
        """现在能不能真的缩放；不能就别吞用户的滚轮。"""
        return (self._backend == "com" and self._app is not None) or \
               self._backend == "inject"

    @property
    def last_error(self) -> str:
        return self._last_err

    def stop(self):
        self._stop.set()
        th = self._th
        if th is not None:
            th.join(1.5)
            if th.is_alive():
                # 钩子线程没退干净就先别放手：否则下次 start() 会装上第二个钩子，
                # 滚一格缩两倍。让上层提示重启。
                return
            self._th = None
        self._app = None
        self._backend = ""
        self._lock_page = 0
        self._bounds_active = False
        self._bounds_page = None
        self._warm.clear()
        self._warm_done.clear()
        reset_zoom()

    @property
    def backend(self) -> str:
        return self._backend

    # ---------------------------------------------------------------- 连接
    def _connect(self):
        now = time.time()
        if now < self._retry_at:
            return False
        try:                                  # COM 在子线程里必须先初始化
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            import win32com.client as wc
        except Exception as exc:
            self._backend = "inject"
            self._last_err = "没有 pywin32：%s" % exc
            self._retry_at = now + 5.0
            return False
        for prog in self.PROGIDS:
            try:
                app = wc.GetActiveObject(prog)
                int(app.ActiveWindow.View.Zoom)     # 探活
                self._app = app
                self._backend = "com"
                self._last_err = ""
                return True
            except Exception as exc:
                self._last_err = str(exc)[:120]
                continue
        self._app = None
        self._backend = ""
        self._retry_at = now + 2.0
        return False

    # ---------------------------------------------------------------- 主循环
    def _loop(self):
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            while not self._stop.is_set():
                self._stop.wait(0.03)
                if self._stop.is_set():
                    return
                try:
                    # 装上钩子之前先把"能不能连上 WPS"弄清楚
                    if self._warm.is_set() and not self._warm_done.is_set():
                        self._connect()
                        self._warm_done.set()
                    dz = take_zoom()
                    if dz:
                        if self._backend == "com" and self._app is not None:
                            if not self._apply(dz):
                                self._backend = ""
                                self._app = None
                        elif self._connect():
                            self._apply(dz)
                        elif self._backend == "inject":
                            # 降级：老办法，对 PowerPoint 有效
                            _push("zoom", 1, dz if abs(dz) <= 1200 else 120)
                    elif self._backend != "com" or self._app is None:
                        # 没有滚轮也保持探活：WPS 晚一点打开也能自己接上
                        self._connect()
                    self._tick += 1
                    if self._app is not None and (
                            self._pan_active() or self._lock_page
                            or self._tick % 6 == 0):
                        try:
                            p = self._page(self._app.ActiveWindow)
                            if p:
                                self._last_page = p
                        except Exception:
                            pass
                    self._keep_page_while_panning()
                    self._guard_page()
                    if (self._bounds_active and self._backend == "com"
                            and self._app is not None
                            and self._last_page and self._last_page != self._bounds_page):
                        # 只在**换页**时补一次：给这一页的版式加 4 个极远小透明形状。
                        # 绝不能每拍都调 ensure：WPS 里读 View.Slide/layout 会打断原生滚动
                        # （实测一滚就跳回上一页）；加完这一次后就只读页码，不动视图了。
                        try:
                            import line_bounds
                            line_bounds.ensure(self._app)
                            # 1.7.13：换页一律用“原生 Ctrl+滚轮 上/下各一格”把黑页拉回中心。
                            # 直接赋 View.Zoom 在 WPS 里没法总把视口拉回来（1.7.11/12 用户仍见黑页）；
                            # 用户的手动办法 Ctrl+滚轮 实测有效，这里用注入的原生鼠标事件照做。
                            try:
                                native_recenter()
                            except Exception:
                                pass
                            p2 = self._page(self._app.ActiveWindow)
                            self._bounds_page = p2 or self._last_page
                        except Exception:
                            pass
                except Exception:
                    self._app = None
                    self._backend = ""
        finally:
            # 关画线模式 / 驱动线程退出：把边界桩删掉，版面恢复原样
            try:
                if self._app is not None:
                    import line_bounds
                    line_bounds.clear(self._app)
            except Exception:
                pass
            self._bounds_active = False
            self._bounds_page = None
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    # ---------------------------------------------------------------- 干活
    def _current(self):
        win = self._app.ActiveWindow
        return win, int(win.View.Zoom)

    def _page(self, win):
        try:
            return int(win.View.Slide.SlideIndex)
        except Exception:
            return 0

    def _apply(self, dz) -> bool:
        try:
            win, cur = self._current()
            step = int(round(dz / 120.0 * ZOOM_PCT_STEP))
            if step == 0:
                step = 1 if dz > 0 else -1
            new = max(ZOOM_MIN, min(ZOOM_MAX, cur + step))
            if new == cur:
                return True
            page = self._page(win)
            win.View.Zoom = new
            if page:
                self._lock_page = page
                self._lock_until = time.time() + PAGE_LOCK_SECS
                if self._page(win) != page:
                    win.View.GotoSlide(page)
            return True
        except Exception as exc:
            self._last_err = str(exc)[:120]
            return False

    def _guard_page(self):
        """缩放后的保护期里，把被 RawInput 滚轮翻走的页拉回来。"""
        if not self._lock_page or self._app is None:
            return
        now = time.time()
        if self._pan_active():
            # 平移期间滚轮是放行的，随时可能滚到页边翻页：一直守着
            self._lock_until = now + PAN_HOLD_SECS
        elif now > self._lock_until:
            self._lock_page = 0
            return
        try:
            win = self._app.ActiveWindow
            if self._page(win) != self._lock_page:
                win.View.GotoSlide(self._lock_page)
        except Exception:
            pass

    # ------------------------------------------------------------ 平移
    def _pan_active(self) -> bool:
        t = _pan["tick"]
        return bool(t) and (time.time() - t) < PAN_HOLD_SECS

    def _keep_page_while_panning(self) -> None:
        """平移时让 WPS 自己滚，但要先把页码钉住。

        用"上一次看到的页码"，而不是现在去读 —— 现在读可能已经是被翻过去
        的那一页，钉住反而把用户送到下一页。
        """
        if not self._pan_active() or self._app is None:
            return
        now = time.time()
        if self._lock_page and self._lock_until > now:
            return
        page = self._last_page
        if not page:
            try:
                page = self._page(self._app.ActiveWindow)
            except Exception:
                return
        if page:
            self._lock_page = page
            self._lock_until = now + PAN_HOLD_SECS


_driver = _ZoomDriver()


# ==================== 钩子 ====================
class MSLLHOOKSTRUCT(ctypes.Structure):
    _fields_ = [
        ("pt", wt.POINT),
        ("mouseData", wt.DWORD),
        ("flags", wt.DWORD),
        ("time", wt.DWORD),
        ("dwExtraInfo", ctypes.c_void_p),
    ]


enabled = {"on": False}


@HOOKPROC
def mouse_proc(nCode, wParam, lParam):
    if nCode != 0:
        return u.CallNextHookEx(None, nCode, wParam, lParam)
    try:
        info = ctypes.cast(lParam, ctypes.POINTER(MSLLHOOKSTRUCT)).contents
        # 自己注入的事件带 MAGIC 标记，放行；否则会无限递归
        if info.flags & LLMHF_INJECTED:
            if not ALLOW_INJECTED or info.dwExtraInfo == MAGIC:
                return u.CallNextHookEx(None, nCode, wParam, lParam)

        if not enabled["on"] or not is_slidedeck():
            return u.CallNextHookEx(None, nCode, wParam, lParam)

        ctrl = bool(u.GetAsyncKeyState(VK_CONTROL) & 0x8000)
        alt = bool(u.GetAsyncKeyState(VK_MENU) & 0x8000)
        shift = bool(u.GetAsyncKeyState(VK_SHIFT) & 0x8000)
        middle = bool(u.GetAsyncKeyState(VK_MBUTTON) & 0x8000)

        # ---------- 滚轮 ----------
        if wParam == WM_MOUSEWHEEL:
            # 1.7.10：所有滚轮都放行，走 WPS 原生行为（不再用 COM 改 Zoom）：
            #   裸滚轮              -> 原生上下平移（由版式里的 4 个边界桩撑大滚动范围，防翻页）
            #   Ctrl + 滚轮         -> 原生粗调缩放（WPS 自己处理）
            #   Shift + 滚轮        -> 原生左右平移
            #   中键按住 / Alt + 滚轮 -> 原生上下平移
            #
            # 全部原样放行，不调 note_pan()/不钉页：钉页会在原生滚动时用 GotoSlide 拉页码，
            # 反而把正在滚的页拉回去；防翻页只交给版式里的 4 个边界桩。
            # 空格不再用作平移键：在 WPS 里按空格会触发打字/进入文本编辑，钩子管不了键盘。
            return u.CallNextHookEx(None, nCode, wParam, lParam)

    except Exception:
        pass
    return u.CallNextHookEx(None, nCode, wParam, lParam)


def native_recenter() -> bool:
    """模拟用户手动按的 Ctrl+滚轮一小格（上滚再下滚，缩放还原），把 WPS 视口拉回中心。

    1.7.12 实测：直接赋 View.Zoom 在 WPS 里并不能总把黑页视口拉回来；
    用户手动 Ctrl+滚轮一次马上回到中心（滚一格放大→居中，再反向一格→缩放还原仍居中）。
    只在前台是 WPS 演示时执行；临时把鼠标放到窗口中心，完事还原。
    """
    try:
        if not is_slidedeck():
            return False
    except Exception:
        return False
    try:
        import win32api
        import win32gui
        hwnd = win32gui.GetForegroundWindow()
        l, t, r, b = win32gui.GetWindowRect(hwnd)
        orig = win32api.GetCursorPos()
    except Exception:
        return False
    try:
        win32api.SetCursorPos(((l + r) // 2, (t + b) // 2))
        time.sleep(0.03)
        for delta in (120, -120):
            u.keybd_event(VK_CONTROL, 0, 0, None)
            time.sleep(0.03)
            u.mouse_event(MOUSEEVENTF_WHEEL, 0, 0,
                          delta & 0xFFFFFFFF, None)
            time.sleep(0.03)
            u.keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, None)
            time.sleep(0.25)
        return True
    except Exception:
        return False
    finally:
        try:
            win32api.SetCursorPos(int(orig[0]), int(orig[1]))
        except Exception:
            pass


# ==================== 开关 ====================
class LineMode(object):
    """画线模式：start() 开，stop() 关，running 看状态。

    钩子装在一条独立线程里（低级鼠标钩子要求安装它的线程自己有消息循环，
    Qt 的事件循环不保证这一点，所以不冒险）。
    """

    def __init__(self):
        self._thread = None
        self._tid = 0
        self._ready = threading.Event()
        self._ok = False
        self._msg = ""

    # ---------------------------------------------------------------- 状态
    @property
    def running(self) -> bool:
        return bool(self._thread is not None and self._thread.is_alive()
                    and self._ok)

    def info(self) -> dict:
        """给功能区看的状态：到底连着没有、为什么连不上。"""
        return {"backend": _driver.backend, "last_error": _driver.last_error,
                "ready": _driver.can_apply()}

    # ---------------------------------------------------------------- 开
    def start(self):
        """返回 (ok, message)。重复调用是安全的。"""
        if self.running:
            return True, "画线模式已经在运行"
        if not _acquire_mutex():
            return False, ("画线模式已经在另一处开着"
                           "（桌面窗口或 WPS 功能区，二选一即可），"
                           "先在那里关掉再来")
        self._ready.clear()
        self._ok = False
        self._msg = ""
        self._thread = threading.Thread(target=self._run,
                                        name="ml-line-hook", daemon=True)
        self._thread.start()
        if not self._ready.wait(3.0):
            self.stop()
            return False, "钩子线程 3 秒内没有就绪"
        if not self._ok:
            self.stop()
            return False, self._msg or "钩子没装上"
        return True, self._msg or "画线模式已开启"

    # ---------------------------------------------------------------- 关
    def stop(self):
        """卸载钩子并停掉那条线程。重复调用是安全的。"""
        enabled["on"] = False
        _driver.stop()
        th = self._thread
        if th is not None:
            if th.is_alive() and self._tid:
                u.PostThreadMessageW(self._tid, WM_QUIT, 0, 0)
            th.join(1.5)
            self._thread = None
            self._tid = 0
        self._ok = False
        _release_mutex()

    # ---------------------------------------------------------------- 内部
    def _run(self):
        msg = wt.MSG()
        # 先把消息队列建起来，否则 stop() 的 PostThreadMessage 会失败
        u.PeekMessageW(ctypes.byref(msg), None, 0, 0, PM_NOREMOVE)
        self._tid = k.GetCurrentThreadId()
        hook = u.SetWindowsHookExW(WH_MOUSE_LL, mouse_proc, None, 0)
        if not hook:
            hook = u.SetWindowsHookExW(WH_MOUSE_LL, mouse_proc,
                                       k.GetModuleHandleW(None), 0)
        if not hook:
            code = ctypes.get_last_error()
            self._ok = False
            self._msg = ("系统不给装鼠标钩子（错误码 %d）。"
                         "常见原因：另一个本程序窗口已经开着，"
                         "或者安全软件拦住了全局钩子。" % code)
            self._ready.set()
            return

        try:
            _ensure_injector()
            _driver.start()
            connected = _driver.warmup(1.5)
            _driver._bounds_active = True
            enabled["on"] = True
            self._ok = True
            self._msg = ("画线模式已开启" if connected else
                         "画线模式已开启，但没连上 WPS 演示：滚轮暂时保持原样"
                         "（打开一份 .pptx 后再按一次即可）")
            self._ready.set()

            while u.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
                u.TranslateMessage(ctypes.byref(msg))
                u.DispatchMessageW(ctypes.byref(msg))
        finally:
            enabled["on"] = False
            self._ok = False
            _driver.stop()
            try:
                u.UnhookWindowsHookEx(hook)
            except Exception:
                pass
            self._ready.set()          # 装钩子失败时也别让 start() 干等


instance = LineMode()


def start():
    return instance.start()


def stop():
    return instance.stop()


def running() -> bool:
    return instance.running


def info() -> dict:
    """模块级入口，桥用它判断"到底连上没有、为什么没连上"。"""
    return instance.info()
