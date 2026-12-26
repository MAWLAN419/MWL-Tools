# -*- coding: utf-8 -*-
"""页面保护类工具：统一大小 / 本页快照 / 还原快照 / 锁定位置。

设计要点
--------
* 所有状态都在桥进程内存里，按 (文档路径, 页标识) 分页保存 —— 文档切换互不干扰。
* 快照只存数据（形状名 + 几何 + 图片裁剪），不存 COM 对象：桥的每个请求都在
  新线程/新 COM 单元里跑，上一请求拿到的对象指针不能跨单元用（这个坑在
  1.1.0 的撤销修复里踩过）。
* 「锁定位置」只锁**当前选中的对象**（没选中就报错提示先选）。看门线程比对这几个对象的
  几何，发现被改就写回去；再装一个低级鼠标钩子（WH_MOUSE_LL）把"落在锁定对象屏幕矩形里的
  左键按下"吞掉；选区里含被锁对象时清掉选区 → 表现上就是"拖不动、点不中、框选不上"。
  本页其它没被锁的对象照常编辑。
  WPS 的对象模型没有 shape.Locked，它的选择窗格也只有眼睛（隐藏）没有锁。
  本页锁定期间，排版 / 统一大小 / 撤销 / 还原快照 都会拒绝执行，提示先解锁。
"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as _wt
import threading
import time
from typing import Dict, List, Optional

import pythoncom

import wps_layout
from wps_layout import WpsError

# msoPicture=13, msoLinkedPicture=11, msoGraphic(SVG)=28
PICTURE_TYPES = (13, 11, 28)
PP_SELECTION_SHAPES = 2

# 容差：WPS 坐标按 0.001 英寸量化，写回后再读会有 ~0.07pt 的误差，别当成"被拖动"
GEOM_TOL = 0.15
CROP_TOL = 5e-4

# 每页最近一次快照
_SNAPSHOTS: Dict[tuple, dict] = {}
# 每页的锁定基准
_LOCKS: Dict[tuple, dict] = {}

# 看门线程的节拍状态：不是每个 0.2s tick 都做完整的几何比对（实测一次全量读要 ~140ms，
# 5 次/秒会把 WPS 拖卡）。鼠标已经被鼠标盾挡住，几何比对只是兜底，
# 所以：选区每 tick 清；鼠标盾矩形每 3 个 tick 刷一次；全量几何每 4 个 tick 比一次。
_TICK = {"n": 0, "key": None, "sel": None}
GEOM_EVERY = 4
SHIELD_EVERY = 3
# 最近一次全量几何读到的 z 序快照：[(name, rec), ...]（1 在最底、末尾在最上）
_LAYERS = {"recs": None}


# ---- 用缓存的 DISPID 直接 Invoke：win32com 的 sh.Left 每次要重新查名字（约 1.2ms），
#      同一个属性第二回却只要 0.17ms。看门线程一秒读上百个属性，这个差别就是 140ms→28ms。
_DISPIDS: Dict[str, int] = {}


def _inv_get(disp, name: str):
    d = _DISPIDS.get(name)
    if d is None:
        r = disp.GetIDsOfNames(name)
        if isinstance(r, (tuple, list)):
            r = r[0]
        d = int(r)
        _DISPIDS[name] = d
    return disp.Invoke(d, 0, pythoncom.DISPATCH_PROPERTYGET, True)


def _fast_name(sh) -> str:
    disp = getattr(sh, "_oleobj_", None)
    if disp is not None and hasattr(disp, "Invoke"):
        try:
            return str(_inv_get(disp, "Name") or "")
        except Exception:
            pass
    return wps_layout._name_of(sh)


def _light_read(sh) -> dict:
    """看门比对用的轻量读：位置/尺寸/旋转/裁剪（不读 LockAspectRatio，写回时才用）。
    真实 COM 对象走缓存的 DISPID；假对象（测试）退回普通属性访问。"""
    disp = getattr(sh, "_oleobj_", None)
    if disp is not None and hasattr(disp, "Invoke"):
        try:
            rec = {"left": float(_inv_get(disp, "Left")),
                   "top": float(_inv_get(disp, "Top")),
                   "w": float(_inv_get(disp, "Width")),
                   "h": float(_inv_get(disp, "Height")),
                   "rot": float(_inv_get(disp, "Rotation")),
                   "crop": None}
            if int(_inv_get(disp, "Type")) in PICTURE_TYPES:
                pf = _inv_get(disp, "PictureFormat")
                pd = getattr(pf, "_oleobj_", None)
                if pd is None:
                    pd = pf
                rec["crop"] = [float(_inv_get(pd, k)) for k in
                               ("CropLeft", "CropRight", "CropTop", "CropBottom")]
            return rec
        except Exception:
            pass
    return _read_full(sh)

# ------------------------------------------------------------------ 鼠标盾（严格锁定）
# 钩子装不上（被安全软件拦）时不报错，退回原来的“被拖了再拉回”。

_WH_MOUSE_LL = 14
_WM_LBUTTONDOWN = 0x0201
_WM_LBUTTONDBLCLK = 0x0203
_PM_NOREMOVE = 0x0000

_u32 = ctypes.WinDLL("user32", use_last_error=True)
_k32 = ctypes.WinDLL("kernel32", use_last_error=True)
_LOWLEVEL_PROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, ctypes.c_int, _wt.WPARAM, _wt.LPARAM)


class _MSLLHOOKSTRUCT(ctypes.Structure):
    _fields_ = [("pt", _wt.POINT), ("mouseData", _wt.DWORD), ("flags", _wt.DWORD),
                ("time", _wt.DWORD), ("dwExtraInfo", ctypes.c_void_p)]


_u32.SetWindowsHookExW.restype = ctypes.c_void_p
_u32.SetWindowsHookExW.argtypes = [ctypes.c_int, _LOWLEVEL_PROC, ctypes.c_void_p, _wt.DWORD]
_u32.UnhookWindowsHookEx.argtypes = [ctypes.c_void_p]
_u32.CallNextHookEx.restype = ctypes.c_ssize_t
_u32.CallNextHookEx.argtypes = [ctypes.c_void_p, ctypes.c_int, _wt.WPARAM, _wt.LPARAM]
_u32.GetForegroundWindow.restype = ctypes.c_void_p
_u32.GetMessageW.argtypes = [ctypes.POINTER(_wt.MSG), ctypes.c_void_p, _wt.UINT, _wt.UINT]
_u32.PeekMessageW.argtypes = [ctypes.POINTER(_wt.MSG), ctypes.c_void_p, _wt.UINT, _wt.UINT, _wt.UINT]
_u32.TranslateMessage.argtypes = [ctypes.POINTER(_wt.MSG)]
_u32.DispatchMessageW.argtypes = [ctypes.POINTER(_wt.MSG)]
_k32.GetModuleHandleW.restype = ctypes.c_void_p
_k32.GetModuleHandleW.argtypes = [ctypes.c_wchar_p]

# 只读快照 (hwnd, x0, y0, x1, y1)；钩子线程里只做内存比较 + 一次 GetForegroundWindow
_SHIELD = None
_HOOK = {"thread": None, "ok": False, "err": ""}


@_LOWLEVEL_PROC
def _shield_proc(nCode, wParam, lParam):
    try:
        sh = _SHIELD
        if nCode == 0 and sh is not None and wParam in (_WM_LBUTTONDOWN, _WM_LBUTTONDBLCLK):
            if _u32.GetForegroundWindow() == sh[0]:
                pt = ctypes.cast(lParam, ctypes.POINTER(_MSLLHOOKSTRUCT)).contents.pt
                for r in sh[1]:
                    if r[0] <= pt.x <= r[2] and r[1] <= pt.y <= r[3]:
                        return 1
    except Exception:
        pass
    return _u32.CallNextHookEx(None, nCode, wParam, lParam)


def _shield_thread():
    msg = _wt.MSG()
    _u32.PeekMessageW(ctypes.byref(msg), None, 0, 0, _PM_NOREMOVE)
    hook = _u32.SetWindowsHookExW(_WH_MOUSE_LL, _shield_proc, None, 0)
    if not hook:
        hook = _u32.SetWindowsHookExW(_WH_MOUSE_LL, _shield_proc,
                                      _k32.GetModuleHandleW(None), 0)
    if not hook:
        _HOOK["err"] = "SetWindowsHookEx 失败（错误码 %d）" % ctypes.get_last_error()
        _HOOK["ok"] = False
        return
    _HOOK["ok"] = True
    _HOOK["err"] = ""
    try:
        while _u32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            _u32.TranslateMessage(ctypes.byref(msg))
            _u32.DispatchMessageW(ctypes.byref(msg))
    finally:
        _HOOK["ok"] = False
        try:
            _u32.UnhookWindowsHookEx(hook)
        except Exception:
            pass


def ensure_shield() -> bool:
    """钩子线程懒启动。装不上返回 False（退回看门拉回）。"""
    th = _HOOK.get("thread")
    if th is not None and th.is_alive():
        return bool(_HOOK.get("ok"))
    th = threading.Thread(target=_shield_thread, name="pw-lock-shield", daemon=True)
    _HOOK["thread"] = th
    th.start()
    th.join(1.0)
    return bool(_HOOK.get("ok"))


def _wps_frame_hwnd(pres) -> int:
    """找 WPS 演示的主窗口句柄（类名 PPxxFrameClass），用标题里的文件名匹配。"""
    try:
        import win32gui
        name = ""
        try:
            name = str(pres.Name or "")
        except Exception:
            pass
        found = []

        def cb(h, _):
            if win32gui.IsWindowVisible(h):
                cls = win32gui.GetClassName(h)
                if cls.startswith("PP") and cls.endswith("FrameClass"):
                    found.append((h, win32gui.GetWindowText(h)))

        win32gui.EnumWindows(cb, None)
        for h, title in found:
            if name and name in title:
                return int(h)
        if len(found) == 1:
            return int(found[0][0])
    except Exception:
        pass
    return 0


def _sub_rect(r, u):
    """矩形 r 减去矩形 u（都是幻灯片坐标 (l,t,r,b)）→ 最多 4 个互不重叠的小矩形。"""
    l, t, rr, b = r
    ul, ut, ur, ub = u
    if ur <= l or ul >= rr or ub <= t or ut >= b:
        return [r]
    out = []
    if ut > t:
        out.append((l, t, rr, ut))          # 上边一条
    if ub < b:
        out.append((l, ub, rr, b))          # 下边一条
    mt, mb = max(t, ut), min(b, ub)
    if mt < mb:
        if ul > l:
            out.append((l, mt, ul, mb))     # 左边一条
        if ur < rr:
            out.append((ur, mt, rr, mb))    # 右边一条
    return out


SHIELD_PAD = 6      # 屏幕像素：盾要比对象矩形多挡一圈（WPS 命中判定比边框宽几个像素）
HANDLE_PAD = 12     # 屏幕像素：选中的未锁对象四周留出手柄区（否则拖角改大小被盾挡住）


def _blocked_slide_rects(ordered, locked_names, selected_names=None, margin=0.0):
    """被锁对象「真正该挡」的滑块坐标矩形。

    ordered = [(name, rec), ...] 按 slide.Shapes 1..n 的 z 序（1 在最底、末尾在最上）。
    如果某个未锁对象盖在被锁对象上面，它的那块区域要从盾里挖掉 —— 否则上面那个
    能点的对象也点不中了。被锁对象盖在上面（或下面没有未锁对象）的部分照旧挡住。
    """
    out = []
    n = len(ordered)
    for i in range(n):
        nm, rec = ordered[i]
        if nm not in locked_names:
            continue
        try:
            l = float(rec["left"]); t = float(rec["top"])
            w = float(rec["w"]); h = float(rec["h"])
        except Exception:
            continue
        rects = [(l, t, l + w, t + h)]
        for j in range(i + 1, n):
            nm2, rec2 = ordered[j]
            if nm2 in locked_names:
                continue                    # 上面也是锁的：照样挡
            try:
                l2 = float(rec2["left"]); t2 = float(rec2["top"])
                w2 = float(rec2["w"]); h2 = float(rec2["h"])
            except Exception:
                continue
            # 这个未锁对象正被选中 → 它的四周一圈（选中手柄伸出去的地方）也让出来
            if margin and selected_names and nm2 in selected_names:
                l2 -= margin; t2 -= margin; w2 += 2 * margin; h2 += 2 * margin
            u = (l2, t2, l2 + w2, t2 + h2)
            new = []
            for r in rects:
                new.extend(_sub_rect(r, u))
            rects = new
            if not rects:
                break
        out.extend(rects)
    return out


def _refresh_shield(app, pres, slide, locked, items=None, ordered=None,
                    selected_names=None) -> None:
    """看门线程算好「被锁对象当前在屏幕上该挡的矩形」；没有锁就把 _SHIELD 清掉。
    _SHIELD = (hwnd, ((x0,y0,x1,y1), ...))。
    ordered 给定时按 z 序把「盖在上面的未锁对象」区域挖掉（图层效果）；没给就按
    锁定时记录的整块矩形（简单兜底）。"""
    global _SHIELD
    if not locked:
        _SHIELD = None
        return
    try:
        win = app.ActiveWindow
        hwnd = _wps_frame_hwnd(pres)
        if not hwnd:
            return
        if ordered is not None:
            # 手柄的尺寸是屏幕像素（不随缩放变），换算成幻灯片 pt 给挖洞用
            span = int(win.PointsToScreenPixelsX(100)) - int(win.PointsToScreenPixelsX(0))
            margin_pt = (HANDLE_PAD * 100.0 / span) if span > 0 else 8.0
            rect_pts = _blocked_slide_rects(ordered, {n for n, _ in (items or [])},
                                            selected_names=selected_names or (),
                                            margin=margin_pt)
        else:
            rect_pts = []
            for _nm, rec in (items or []):
                try:
                    l = float(rec.get("left", 0.0)); t = float(rec.get("top", 0.0))
                    rect_pts.append((l, t, l + float(rec.get("w", 0.0)),
                                     t + float(rec.get("h", 0.0))))
                except Exception:
                    continue
        rects = []
        for (l, t, rr, b) in rect_pts:
            try:
                x0 = int(win.PointsToScreenPixelsX(l))
                y0 = int(win.PointsToScreenPixelsY(t))
                x1 = int(win.PointsToScreenPixelsX(rr))
                y1 = int(win.PointsToScreenPixelsY(b))
                if x1 < x0:
                    x0, x1 = x1, x0
                if y1 < y0:
                    y0, y1 = y1, y0
                if x1 - x0 >= 2 and y1 - y0 >= 2:
                    rects.append((x0 - SHIELD_PAD, y0 - SHIELD_PAD,
                                  x1 + SHIELD_PAD, y1 + SHIELD_PAD))
            except Exception:
                continue
        _SHIELD = (hwnd, tuple(rects)) if rects else None
    except Exception:
        # 这是看门线程的瞬时 COM 失败（对话框刚关、WPS 正忙）：保留上一次的矩形，
        # 别在这里把鼠标盾撤掉 —— 否则紧接着的一下点击会从空档里漏过去。
        pass


def _filter_locked_selection(app, slide, locked_names) -> int:
    """选区里含被锁对象时（框选盖到 / Ctrl+A / 锁定时）——只把被锁的踢出去，
    保留下来的未锁对象继续选中（不是把整个选区清空）。
    没有未锁对象可留才 Unselect。返回是否动过选区。"""
    if not locked_names:
        return 0
    try:
        sel = app.ActiveWindow.Selection
        if int(sel.Type) != PP_SELECTION_SHAPES:
            return 0
        rng = sel.ShapeRange
        cnt = int(rng.Count)
        keep_names = []
        hit = False
        for i in range(1, cnt + 1):
            nm = _fast_name(rng(i))
            if nm in locked_names:
                hit = True
            else:
                keep_names.append(nm)
        if not hit:
            return 0
        if not keep_names:
            sel.Unselect()
            return 1
        # 找出保留下来的对象在 slide.Shapes 里的序号 → Range(...).Select()
        idx = []
        shapes = slide.Shapes
        n = int(shapes.Count)
        for i in range(1, n + 1):
            nm = _fast_name(shapes.Item(i))
            if nm in keep_names:
                idx.append(i)
        sel.Unselect()
        if idx:
            try:
                slide.Shapes.Range(tuple(idx)).Select()
            except Exception:
                pass
        return 1
    except Exception:
        return 0


def _selected_names(app):
    """当前选中的对象名（Type 2 才有）；读不到就当没有。"""
    try:
        sel = app.ActiveWindow.Selection
        if int(sel.Type) != PP_SELECTION_SHAPES:
            return ()
        rng = sel.ShapeRange
        return tuple(_fast_name(rng(i)) for i in range(1, int(rng.Count) + 1))
    except Exception:
        return ()


# ------------------------------------------------------------------ helpers

def _is_picture(sh) -> bool:
    try:
        return int(sh.Type) in PICTURE_TYPES
    except Exception:
        return False


def _key(pres, slide) -> tuple:
    return wps_layout._stack_key(
        wps_layout._doc_key(pres),
        wps_layout._slide_id_of(slide),
        wps_layout._slide_index_of(slide))


def _doc_info(pres, slide) -> dict:
    return {"doc": wps_layout._doc_key(pres),
            "slide": wps_layout._slide_index_of(slide),
            "slide_id": wps_layout._slide_id_of(slide)}


def _read_full(sh) -> dict:
    """一个形状的完整几何记录（可写回）。图片额外记录裁剪与锁定。"""
    rec = {"left": float(sh.Left), "top": float(sh.Top),
           "w": float(sh.Width), "h": float(sh.Height)}
    try:
        rec["rot"] = float(sh.Rotation)
    except Exception:
        rec["rot"] = 0.0
    if _is_picture(sh):
        try:
            pf = sh.PictureFormat
            rec["crop"] = [float(pf.CropLeft), float(pf.CropRight),
                           float(pf.CropTop), float(pf.CropBottom)]
        except Exception:
            rec["crop"] = None
        try:
            rec["lock"] = float(sh.LockAspectRatio)
        except Exception:
            rec["lock"] = None
    return rec


def _write_full(sh, rec: dict) -> None:
    """把一条记录写回形状（先解锁纵横比，写完再恢复）。"""
    lock = rec.get("lock")
    try:
        sh.LockAspectRatio = 0
    except Exception:
        pass
    # 先设旋转再设位置：旋转过的形状 Left/Top 是"旋转后外接框"的坐标，
    # 先写 Left/Top 再改 Rotation 会让位置整体偏掉（实测偏了十几 pt）。
    try:
        sh.Rotation = float(rec.get("rot", 0.0))
    except Exception:
        pass
    sh.Left = float(rec["left"])
    sh.Top = float(rec["top"])
    sh.Width = float(rec["w"])
    sh.Height = float(rec["h"])
    crop = rec.get("crop")
    if crop is not None:
        pf = sh.PictureFormat
        pf.CropLeft, pf.CropRight, pf.CropTop, pf.CropBottom = [float(c) for c in crop]
    if lock is not None:
        try:
            sh.LockAspectRatio = lock
        except Exception:
            pass


def _page_items(slide) -> List[tuple]:
    """本页顶层形状 → [(名字, 记录)]（组合内部不单独记）。"""
    out = []
    shapes = slide.Shapes
    for i in range(1, int(shapes.Count) + 1):
        sh = shapes.Item(i)
        out.append((wps_layout._name_of(sh), _read_full(sh)))
    return out


def _by_name(slide) -> dict:
    pool: dict = {}
    try:
        shapes = slide.Shapes
        for i in range(1, int(shapes.Count) + 1):
            sh = shapes.Item(i)
            pool.setdefault(wps_layout._name_of(sh), []).append(sh)
    except Exception:
        pass
    return pool


def _changed(cur: dict, want: dict) -> bool:
    for k in ("left", "top", "w", "h"):
        if abs(cur.get(k, 0.0) - want.get(k, 0.0)) > GEOM_TOL:
            return True
    if abs(cur.get("rot", 0.0) - want.get("rot", 0.0)) > 0.05:
        return True
    c, w = cur.get("crop"), want.get("crop")
    if w is not None and c is not None:
        if any(abs(c[i] - w[i]) > CROP_TOL for i in range(4)):
            return True
    return False


# ------------------------------------------------------------------ 版式锁定
#
# 1.5.0 起「锁定」不再用鼠标钩子模拟（边缘/手柄/缩放总有漏），改成 WPS 原生机制：
#   把选中的对象搬到这一页专有的「自定义版式」里，再让这一页用这个版式。
#   版式上的对象在普通视图里点不中、框选不上、拖不动、改不了大小 —— 全由 WPS 自己保证。
#   其它没锁的对象还在幻灯片上，照常编辑。
#   解锁：把版式里的对象复制回幻灯片，切回原版式，删掉临时版式。
#   （WPS 的 COM：slide.CustomLayout = xxx 赋值会被忽略；要用 slide.Layout = 32
#     (ppLayoutCustom) 来应用刚刚 Add 的那个自定义版式，实测有效。）

LOCK_LAYOUT_PREFIX = "ML锁定-"
CLONE_LAYOUT_PREFIX = "ML版式-"      # 自定义版式页：本页专用副本（原版式保留）


def _find_layout_by_name(pres, name):
    try:
        cl = pres.SlideMaster.CustomLayouts
        for i in range(1, int(cl.Count) + 1):
            if cl(i).Name == name:
                return cl(i)
    except Exception:
        pass
    return None


def _layout_name_of(nl) -> str:
    try:
        return str(nl.Name)
    except Exception:
        return ""


def _new_lock_layout(pres, slide, orig_layout: int):
    """新建一个空的私有自定义版式（带唯一名字，编码原版式枚举以便恢复）。"""
    cl = pres.SlideMaster.CustomLayouts
    # Add(1)：插到整个 CustomLayouts 集合的最前面。
    # WPS 的 slide.Layout = 32 套用的是“集合里的第一个（非标准）版式”，
    # 所以插到 1 才能保证套上的就是我们刚建的这个（1.6.0 起；1.5.0 用
    # “当前版式序号”在多页连续锁定时可能套到之前建的错误版式）。
    nl = cl.Add(1)
    # 把 WPS 新带的占位符删光，做成干净的空版式
    # （否则应用后页面上会冒出「单击此处添加标题」）
    for i in range(int(nl.Shapes.Count), 0, -1):
        try:
            nl.Shapes(i).Delete()
        except Exception:
            pass
    suffix = int(time.time() * 1000) % 100000
    wanted = "%s%d-%05d" % (LOCK_LAYOUT_PREFIX, int(orig_layout), suffix)
    try:
        nl.Name = wanted
    except Exception:
        pass
    return nl, _layout_name_of(nl)


def _clone_base_from_name(name):
    """从 'ML版式-<base>-<rand>' 解析原版式形状数 base。"""
    try:
        return int(str(name).split("-")[1])
    except Exception:
        return None


def _slides_using_layout(pres, lname) -> int:
    n = 0
    try:
        for i in range(1, int(pres.Slides.Count) + 1):
            try:
                s = pres.Slides(i)
                if int(s.Layout) == 32 and _layout_name_of(s.CustomLayout) == lname:
                    n += 1
            except Exception:
                pass
    except Exception:
        pass
    return n


def _order_names(slide):
    try:
        return [str(slide.Shapes(i).Name) for i in range(1, int(slide.Shapes.Count) + 1)]
    except Exception:
        return []


def _restore_order(slide, order) -> bool:
    """解锁后还原 z 序：**锁定前的原对象保持原来的相对顺序（底→顶），
    锁定期间新加的对象留在最上层（保持它们之间的先后）**。

    做法：desired = [order 里还存在的老名字（按 order）] + [cur 里剩下的新名字（按 cur）]；
    再按 desired 逐个 Shape.ZOrder(0)。1.6.0 只对 order 做 ZOrder(0)，
    会把锁定期间新加的对象压到最底下 —— 1.7.1 修。
    """
    if not order:
        return False
    order = [str(x) for x in order]
    try:
        cur = _order_names(slide)
        if cur == order:
            return True
    except Exception:
        return False
    counts = {}
    for nm in cur:
        counts[nm] = counts.get(nm, 0) + 1
    desired = []
    for nm in order:
        if counts.get(nm, 0) > 0:
            desired.append(nm)
            counts[nm] -= 1
    # 剩下的（不在锁定前 order 里的）就是锁定期间新加的 / 其它后来出现的：留在最上面
    for nm in cur:
        if counts.get(nm, 0) > 0:
            desired.append(nm)
            counts[nm] -= 1
    if cur == desired:
        return True
    try:
        allsh = [slide.Shapes(i) for i in range(1, int(slide.Shapes.Count) + 1)]
        used = [False] * len(allsh)
        seq = []
        for nm in desired:
            for idx, sh in enumerate(allsh):
                if not used[idx] and str(sh.Name) == nm:
                    used[idx] = True
                    seq.append(sh)
                    break
        for sh in seq:
            try:
                sh.ZOrder(0)      # msoBringToFront
            except Exception:
                pass
        return _order_names(slide) == desired
    except Exception:
        return False


def _enforce_unlock_geometry(slide, items) -> dict:
    """解锁搬回后，按锁定前的 _read_full 记录写回几何（旋转先设再写位置），
    并量出写回前/后的最大位置、大小、旋转偏差。

    解锁时 WPS 有时会给搬回来的“插入元素”（文本框/矩形等）改名
    （例 文本框 25 → 文本框 1）。名字对不上时用几何记录找回对应形状、改回原名，
    后面的 z 序还原（按名字查找）才找得到。

    返回给前端用于「解锁后位置变化量」提示（单位 pt / 度）。
    """
    allsh = []
    try:
        for i in range(1, int(slide.Shapes.Count) + 1):
            allsh.append((i, slide.Shapes(i)))
    except Exception:
        pass
    used = set()
    out = {"max_position_delta_pt": 0.0, "max_size_delta_pt": 0.0,
           "max_rotation_delta_deg": 0.0, "after_max_position_delta_pt": 0.0,
           "after_max_size_delta_pt": 0.0, "items": [], "renamed": []}

    def _d(cur, rec):
        return (max(abs(float(cur.get("left", 0)) - float(rec.get("left", 0))),
                    abs(float(cur.get("top", 0)) - float(rec.get("top", 0)))),
                max(abs(float(cur.get("w", 0)) - float(rec.get("w", 0))),
                    abs(float(cur.get("h", 0)) - float(rec.get("h", 0)))),
                abs(float(cur.get("rot", 0)) - float(rec.get("rot", 0))))

    for nm, rec in items or []:
        try:
            found = None
            for idx, sh in allsh:
                if idx in used:
                    continue
                try:
                    if str(sh.Name) == str(nm):
                        found = (idx, sh)
                        break
                except Exception:
                    pass
            if found is None:
                # 名字被 WPS 改了：按几何（位置/大小/旋转）找回对应形状
                for idx, sh in allsh:
                    if idx in used:
                        continue
                    try:
                        cur0 = _read_full(sh)
                        d0 = _d(cur0, rec)
                        if d0[0] <= 0.05 and d0[1] <= 0.05 and d0[2] <= 0.05:
                            found = (idx, sh)
                            break
                    except Exception:
                        pass
            if found is None:
                continue
            used.add(found[0])
            sh = found[1]
            oldnm = str(sh.Name)
            cur = _read_full(sh)
            dp, ds, dr = _d(cur, rec)
            if dp > 0.005 or ds > 0.005 or dr > 0.005:
                out["items"].append({"name": str(nm), "position_delta_pt": round(dp, 3),
                                      "size_delta_pt": round(ds, 3),
                                      "rotation_delta_deg": round(dr, 3)})
            out["max_position_delta_pt"] = max(out["max_position_delta_pt"], dp)
            out["max_size_delta_pt"] = max(out["max_size_delta_pt"], ds)
            out["max_rotation_delta_deg"] = max(out["max_rotation_delta_deg"], dr)
            if oldnm != str(nm):
                try:
                    sh.Name = str(nm)
                    out["renamed"].append({"from": oldnm, "to": str(nm)})
                except Exception:
                    pass
            # 无论是否有偏差，都把锁定前记录写回去（容差内的浮点写回到精确值）
            _write_full(sh, rec)
            cur2 = _read_full(sh)
            dp2, ds2, _dr2 = _d(cur2, rec)
            out["after_max_position_delta_pt"] = max(out["after_max_position_delta_pt"], dp2)
            out["after_max_size_delta_pt"] = max(out["after_max_size_delta_pt"], ds2)
        except Exception:
            continue
    for k in ("max_position_delta_pt", "max_size_delta_pt", "max_rotation_delta_deg",
              "after_max_position_delta_pt", "after_max_size_delta_pt"):
        out[k] = round(out[k], 3)
    return out


def _clone_page_layout(pres, slide):
    """自定义版式页 → 复制一份“本页专用”的版式副本并切过去。

    做法：CustomLayouts.Add(1) 建空版式 → 删掉默认占位符 → 原版式的每个形状
    Copy→Paste 进新副本 → 重命名 ML版式-<base>-<rand> → slide.Layout 先 12 再 32
    （已经是 32 时再赋 32 是空操作，必须先赋一个标准值；WPS 会把集合里第一个
    版式作为 32 的目标 —— 新副本在 index 1，所以会套上它）。
    原版式保留不动（同版式的其它页不受影响）。返回 (新副本, 名字, base)。
    """
    L = slide.CustomLayout
    orig_name = _layout_name_of(L)
    cl = pres.SlideMaster.CustomLayouts
    nl = cl.Add(1)
    for i in range(int(nl.Shapes.Count), 0, -1):
        try:
            nl.Shapes(i).Delete()
        except Exception:
            pass
    for i in range(1, int(L.Shapes.Count) + 1):
        try:
            sh = L.Shapes(i)
            sh.Copy()
            time.sleep(0.25)
            nl.Shapes.Paste()
            time.sleep(0.05)
        except Exception as exc:
            raise WpsError("复制自定义版式的内容失败：%s" % exc) from exc
    base = int(nl.Shapes.Count)
    suffix = int(time.time() * 1000) % 100000
    wanted = "%s%d-%05d" % (CLONE_LAYOUT_PREFIX, base, suffix)
    try:
        nl.Name = wanted
    except Exception:
        pass
    lname = _layout_name_of(nl)
    try:
        slide.Layout = 12
        time.sleep(0.15)
        slide.Layout = 32
        time.sleep(0.2)
    except Exception as exc:
        raise WpsError("切到复制版式失败：%s" % exc) from exc
    now = _layout_name_of(slide.CustomLayout)
    if now != lname:
        raise WpsError("复制版式没有生效：WPS 把这一页切到了“%s”。原版式“%s”还在，"
                       "可以手动从「开始→版式」选回去。" % (now, orig_name))
    return nl, lname, base


def _restore_clone_extras(slide, nl, base) -> int:
    """把自定义版式副本里多出来的（被锁的）形状从后往前搬回幻灯片；原副本内容不动。"""
    done = 0
    while int(nl.Shapes.Count) > int(base):
        sh = nl.Shapes(int(nl.Shapes.Count))
        sh.Copy()
        time.sleep(0.25)
        slide.Shapes.Paste()
        sh.Delete()
        done += 1
    return done


def _maybe_recover_lock(pres, slide) -> bool:
    """桥重启过（内存里的 _LOCKS 没了）但文档里还留着我们的版式锁：
    凭版式名（ML锁定-<原版式枚举>-<随机>）把锁定记录重建出来，让「解锁」还能用。"""
    key = _key(pres, slide)
    if key in _LOCKS:
        return True
    try:
        if int(slide.Layout) != 32:
            return False
        nm = str(slide.CustomLayout.Name or "")
    except Exception:
        return False
    if nm.startswith(CLONE_LAYOUT_PREFIX):
        # 自定义版式页的副本锁：副本原有 base 个形状，锁定对象是之后追加在末尾的。
        base = _clone_base_from_name(nm)
        try:
            nl = slide.CustomLayout
            cnt = int(nl.Shapes.Count)
            if base is None or cnt <= base:
                return False
            items = []
            for i in range(base + 1, cnt + 1):
                sh = nl.Shapes(i)
                items.append((_fast_name(sh), _read_full(sh)))
            _LOCKS[key] = dict(_doc_info(pres, slide), when=time.time(), items=items,
                               fixed=0, mode="clone", layout_name=nm,
                               orig_layout=32, orig_layout_name="",
                               base_count=base, order=None)
            return True
        except Exception:
            return False
    if not nm.startswith(LOCK_LAYOUT_PREFIX):
        return False
    try:
        parts = nm.split("-")
        orig = int(parts[1])
    except Exception:
        orig = 12
    try:
        items = []
        nl = slide.CustomLayout
        for i in range(1, int(nl.Shapes.Count) + 1):
            sh = nl.Shapes(i)
            items.append((_fast_name(sh), _read_full(sh)))
        _LOCKS[key] = dict(_doc_info(pres, slide), when=time.time(), items=items,
                           fixed=0, mode="layout", layout_name=nm,
                           orig_layout=orig, orig_layout_name="")
        return True
    except Exception:
        return False


def is_locked(pres, slide) -> bool:
    if _key(pres, slide) in _LOCKS:
        return True
    return _maybe_recover_lock(pres, slide)


def has_locks() -> bool:
    return bool(_LOCKS)


def selected_shapes(app) -> List:
    """当前选中的顶层形状（任意类型：图片 / 文本框 / 形状 / 组合）。"""
    try:
        sel = app.ActiveWindow.Selection
        if int(sel.Type) != PP_SELECTION_SHAPES:
            return []
        rng = sel.ShapeRange
        return [rng(i) for i in range(1, int(rng.Count) + 1)]
    except Exception:
        return []


def _move_selected_into_layout(slide, nl, sels):
    """把 sels 里的形状 复制→粘贴进版式→删掉幻灯片上的原件。返回 [(name, rec), ...]"""
    moved = []
    for sh in sels:
        nm = _fast_name(sh)
        if not nm:
            continue
        rec = _read_full(sh)
        try:
            sh.Copy()
            time.sleep(0.25)
            nl.Shapes.Paste()
            sh.Delete()
            moved.append((nm, rec))
        except Exception as exc:
            raise WpsError("把对象搬到锁定版式失败（%s）：%s" % (nm, exc)) from exc
    return moved


def _restore_layout_shapes(slide, nl) -> int:
    """把版式 nl 里的形状逐个复制回幻灯片，并从版式删掉。返回数量。"""
    done = 0
    while True:
        cnt = int(nl.Shapes.Count)
        if cnt <= 0:
            break
        sh = nl.Shapes(1)
        sh.Copy()
        time.sleep(0.25)
        slide.Shapes.Paste()
        sh.Delete()
        done += 1
    return done


def _unlock_page(pres, slide, ent) -> None:
    if ent.get("mode") in ("clone", "own"):
        # 自定义版式页：形状在“本页自己的版式”里（原版式形状 + 之后追加的锁对象）；
        # 只把多出来的（被锁）形状从末尾搬回幻灯片，原版式内容不动。
        nm = ent.get("layout_name") or ""
        nl = slide.CustomLayout if _layout_name_of(slide.CustomLayout) == nm else _find_layout_by_name(pres, nm)
        if nl is None:
            raise WpsError("解锁失败：找不到这一页的版式副本“%s”。" % nm)
        base = int(ent.get("base_count") or 0)
        try:
            _restore_clone_extras(slide, nl, base)
        except Exception as exc:
            raise WpsError("解锁失败：%s" % exc) from exc
        if int(nl.Shapes.Count) != base:
            raise WpsError("解锁后版式里仍有 %d 个形状（原版式应为 %d 个）。"
                           % (int(nl.Shapes.Count), base))
        meas = _enforce_unlock_geometry(slide, ent.get("items"))
        _restore_order(slide, ent.get("order"))
        if ent.get("mode") == "own" and ent.get("orig_layout_name"):
            try:
                nl.Name = str(ent.get("orig_layout_name"))
            except Exception:
                pass
        return meas
    nm = ent.get("layout_name") or ""
    nl = slide.CustomLayout if _layout_name_of(slide.CustomLayout) == nm else _find_layout_by_name(pres, nm)
    try:
        if nl is not None:
            _restore_layout_shapes(slide, nl)
        orig = int(ent.get("orig_layout") or 12)
        slide.Layout = orig
        time.sleep(0.1)
        if nl is not None:
            nl.Delete()
        meas = _enforce_unlock_geometry(slide, ent.get("items"))
        _restore_order(slide, ent.get("order"))
        return meas
    except Exception as exc:
        raise WpsError("解锁失败：%s" % exc) from exc


def lock_set(want: str = "") -> dict:
    """want: on（锁当前选中的对象；已锁时再选新对象按 on 追加）/ off（解锁本页）/
    toggle（兼容）/ ''（查询当前页状态）。"""
    app = wps_layout.connect()
    pres, slide = wps_layout.active_slide(app)
    _maybe_recover_lock(pres, slide)
    key = _key(pres, slide)
    on = key in _LOCKS
    was_on = on
    want = (want or "").strip().lower()
    if want == "toggle":
        want = "off" if on else "on"
    added = 0
    shift = None

    if want == "on" and not on:
        sels = selected_shapes(app)
        if not sels:
            raise WpsError("先在页面上选中要锁定的对象（按住 Ctrl 可多选），"
                           "再按「锁定」。\n没选中就不知道要锁哪个 —— 现在不会锁整页了。")
        orig = int(slide.Layout)
        if orig == 32:
            # ---- 自定义版式页（1.6.0，仅“本页独用”的版式）----
            # WPS 无法把某个自定义版式再指定回某一页（CustomLayout 赋值无效，Layout=32
            # 只会套集合里第一个版式）；实测 Copy/Paste 占位符做的“版式副本”会让原模板页
            # 的占位符错位（不可用）。所以只处理**这一页独占的自定义版式**：
            # 不切版式、不改样式，直接把锁的对象搬进这一页当前的版式里（它只属于这页）。
            # 共享的自定义版式（别的页也在用的）仍然明确拒绝，避免影响同版式的其它页。
            cur_name = _layout_name_of(slide.CustomLayout)
            nuse = _slides_using_layout(pres, cur_name)
            if nuse != 1:
                raise WpsError(
                    "这一页用的自定义版式「%s」还被另外 %d 页共用。\n"
                    "WPS 不支持把某个自定义版式单独指定给一页，所以共用的自定义版式没法"
                    "只在这一页锁（会把锁的对象显示到别的页上）。\n"
                    "可以先把这一页的版式换成标准版式或本页独用的版式再锁。"
                    % (cur_name, max(0, nuse - 1)))
            nl = slide.CustomLayout
            base = int(nl.Shapes.Count)
            orig_name = cur_name
            # 临时改名带 ML版式-<base>- 前缀：桥重启后还能凭名字恢复锁定记录；
            # 解锁成功后改回原名。
            lname = cur_name
            try:
                lname = "%s%d-%05d" % (CLONE_LAYOUT_PREFIX, base, int(time.time() * 1000) % 100000)
                nl.Name = lname
            except Exception:
                lname = cur_name
            order = _order_names(slide)
            try:
                items = _move_selected_into_layout(slide, nl, sels)
                if not items:
                    raise WpsError("选中的对象读不到名字，没法锁。")
            except Exception:
                try:
                    _restore_clone_extras(slide, nl, base)
                    _restore_order(slide, order)
                    try:
                        nl.Name = orig_name
                    except Exception:
                        pass
                except Exception:
                    pass
                raise
            _LOCKS[key] = dict(_doc_info(pres, slide), when=time.time(), items=items,
                               fixed=0, mode="own", layout_name=lname,
                               orig_layout=32, orig_layout_name=orig_name,
                               base_count=base, order=order)
            on = True
            added = len(items)
        else:
            orig_name = str(slide.CustomLayout.Name or "")
            order = _order_names(slide)
            nl, lname = _new_lock_layout(pres, slide, orig)
            try:
                items = _move_selected_into_layout(slide, nl, sels)
                if not items:
                    raise WpsError("选中的对象读不到名字，没法锁。")
                slide.Layout = 32          # 应用刚建的这个自定义版式（WPS 用这个才生效）
                time.sleep(0.15)
                if _layout_name_of(slide.CustomLayout) != lname:
                    raise WpsError("版式切换没成功（WPS 没有应用新建的版式）。")
            except Exception:
                try:
                    _restore_layout_shapes(slide, nl)
                    slide.Layout = orig
                except Exception:
                    pass
                try:
                    nl.Delete()
                except Exception:
                    pass
                raise
            _LOCKS[key] = dict(_doc_info(pres, slide), when=time.time(), items=items,
                               fixed=0, mode="layout", layout_name=lname,
                               orig_layout=orig, orig_layout_name=orig_name,
                               order=order)
            on = True
            added = len(items)

    elif want == "on" and on:
        ent0 = _LOCKS.get(key)
        if ent0 is not None:
            sels = selected_shapes(app)
            if sels:
                nl = _find_layout_by_name(pres, ent0.get("layout_name"))
                if nl is None:
                    raise WpsError("找不到锁定版式，没法追加。先「解锁」再重新锁。")
                have = {n for n, _ in ent0.get("items") or []}
                picked = []
                for sh in sels:
                    nm = _fast_name(sh)
                    if nm and nm not in have:
                        picked.append(sh)
                        have.add(nm)
                if picked:
                    new_items = _move_selected_into_layout(slide, nl, picked)
                    ent0["items"].extend(new_items)
                    added = len(new_items)

    elif want == "off" and on:
        ent = _LOCKS.get(key)
        if ent is not None:
            shift = _unlock_page(pres, slide, ent)
        _LOCKS.pop(key, None)
        on = False

    ent = _LOCKS.get(key)
    locked_names = [n for n, _ in ent.get("items") or []] if ent else []
    return {"on": on, "count": len(locked_names), "pages": len(_LOCKS),
            "fixed": 0, "shield": False, "shield_err": "",
            "ticks": _TICK["n"], "shield_rects": 0,
            "layers": 0, "was_on": was_on, "added": added,
            "locked": locked_names, "mode": "layout", "shift": shift}


def watchdog_tick() -> int:
    """版式锁定后不需要看门（WPS 自己不让选）。保留函数只为兼容桥的调用。"""
    return 0


# ------------------------------------------------------------------ 本页快照

def take_snapshot() -> dict:
    app = wps_layout.connect()
    pres, slide = wps_layout.active_slide(app)
    if is_locked(pres, slide):
        raise WpsError("这一页有锁定的对象（在锁定版式里），先「解锁」再拍快照。")
    items = _page_items(slide)
    key = _key(pres, slide)
    _SNAPSHOTS[key] = dict(_doc_info(pres, slide), when=time.time(), items=items)
    return {"count": len(items),
            "when": time.strftime("%H:%M:%S", time.localtime(_SNAPSHOTS[key]["when"]))}


def snapshot_status() -> dict:
    app = wps_layout.connect()
    pres, slide = wps_layout.active_slide(app)
    snap = _SNAPSHOTS.get(_key(pres, slide))
    return {"has": snap is not None,
            "count": len(snap["items"]) if snap else 0,
            "when": (time.strftime("%H:%M:%S", time.localtime(snap["when"]))
                     if snap else "")}


def restore_snapshot() -> dict:
    app = wps_layout.connect()
    pres, slide = wps_layout.active_slide(app)
    key = _key(pres, slide)
    if is_locked(pres, slide):
        raise WpsError("这一页的位置已经锁定，先点一下「解锁」，再还原快照。")
    snap = _SNAPSHOTS.get(key)
    if not snap:
        raise WpsError("这一页还没有快照。\n先点「本页快照」把现在的位置存下来。")
    pool = _by_name(slide)
    done = failed = 0
    missing = []
    for name, rec in snap.get("items") or []:
        bucket = pool.get(name) or []
        sh = bucket.pop() if bucket else None
        if sh is None:
            failed += 1
            missing.append(name)
            continue
        try:
            _write_full(sh, rec)
            done += 1
        except Exception:
            failed += 1
            missing.append(name)
    if failed and not done:
        raise WpsError("还原失败：快照里的对象在页面上都找不到了（可能被删除或改名）。")
    msg = "已还原 %d 个对象（%s 的快照）" % (done, time.strftime(
        "%H:%M:%S", time.localtime(snap["when"])))
    if failed:
        msg += "；%d 个找不到（%s）" % (failed, "、".join(missing[:5]))
    return {"count": done, "failed": failed, "missing": missing[:8], "msg": msg}


# ------------------------------------------------------------------ 统一大小

def selection_pictures(app) -> List:
    """当前选中的图片形状（只算图片类：Picture / LinkedPicture / SVG）。"""
    try:
        sel = app.ActiveWindow.Selection
        if int(sel.Type) != PP_SELECTION_SHAPES:
            return []
        rng = sel.ShapeRange
        out = []
        for i in range(1, int(rng.Count) + 1):
            sh = rng(i)
            if _is_picture(sh):
                out.append(sh)
        return out
    except Exception:
        return []


def _extra_crop_for(r_vis: float, target_ratio: float) -> dict:
    """把可见内容比例 r_vis 裁到 target_ratio 需要的居中裁剪（相对可见区域）。"""
    if r_vis <= 0 or target_ratio <= 0:
        return {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}
    if r_vis > target_ratio * (1 + 1e-9):
        e = (1.0 - target_ratio / r_vis) / 2.0
        return {"left": e, "right": e, "top": 0.0, "bottom": 0.0}
    if r_vis < target_ratio * (1 - 1e-9):
        e = (1.0 - r_vis / target_ratio) / 2.0
        return {"left": 0.0, "right": 0.0, "top": e, "bottom": e}
    return {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}


def unify_pics(pics, base: str = "largest", mode: str = "both") -> dict:
    """把一组图片形状统一到"基准"那张的大小。

    mode:
      both  —— 同宽同高；可见内容比例不同时，居中裁切填满（不变形）
      width —— 统一宽度，高度按各自比例（不裁剪）
      height—— 统一高度，宽度按各自比例（不裁剪）
    base: largest(面积最大) / smallest / first
    """
    ps = [p for p in pics if _is_picture(p)]
    if len(ps) < 2:
        raise WpsError("先选中至少两张图片（按住 Ctrl 多选），再按「统一大小」。")
    if base == "first":
        ref = ps[0]
    elif base == "smallest":
        ref = min(ps, key=lambda s: float(s.Width) * float(s.Height))
    else:
        ref = max(ps, key=lambda s: float(s.Width) * float(s.Height))
    ref_w, ref_h = float(ref.Width), float(ref.Height)
    mode = (mode or "both").lower()
    if mode not in ("both", "width", "height"):
        mode = "both"

    before = [(wps_layout._name_of(p), wps_layout._read_box(p)) for p in ps]
    measured = []                       # 先全部读出来，算错了不留半截改动
    cropped = 0
    for p in ps:
        try:
            cur_w, cur_h = float(p.Width), float(p.Height)
            pf = p.PictureFormat
            cur_crop = [float(pf.CropLeft), float(pf.CropRight),
                        float(pf.CropTop), float(pf.CropBottom)]
        except Exception as exc:
            raise WpsError("读图片参数失败：%s" % exc) from exc
        if mode == "width":
            factor = ref_w / cur_w if cur_w > 0 else 1.0
            measured.append((p, float(p.Left), float(p.Top), ref_w, cur_h * factor,
                             cur_crop, False))
        elif mode == "height":
            factor = ref_h / cur_h if cur_h > 0 else 1.0
            measured.append((p, float(p.Left), float(p.Top), cur_w * factor, ref_h,
                             cur_crop, False))
        else:
            try:
                r_vis = wps_layout.shape_ratio(p)
            except Exception:
                r_vis = (cur_w / cur_h) if cur_h else 1.0
            extra = _extra_crop_for(r_vis, ref_w / ref_h if ref_h else 1.0)
            crop = wps_layout.compose_crop(cur_crop, extra)
            did = any(extra.values())
            cropped += 1 if did else 0
            measured.append((p, float(p.Left), float(p.Top), ref_w, ref_h, crop, did))

    for (p, left, top, w, h, crop, _did) in measured:
        if isinstance(crop, dict):
            crop_d = crop
        else:
            crop_d = {"left": crop[0], "right": crop[1],
                      "top": crop[2], "bottom": crop[3]}
        try:
            wps_layout.apply_box(p, left, top, w, h, crop_d)
        except Exception as exc:
            raise WpsError("统一大小时写形状失败：%s" % exc) from exc

    return {"count": len(ps), "base_width_pt": round(ref_w, 2),
            "base_height_pt": round(ref_h, 2), "mode": mode, "base": base,
            "cropped": cropped, "before": before}


def selection_elements(app) -> List:
    """当前选中的顶层形状，任意类型（图片/文本框/形状/组合…）。"""
    try:
        sel = app.ActiveWindow.Selection
        if int(sel.Type) != PP_SELECTION_SHAPES:
            return []
        rng = sel.ShapeRange
        return [rng(i) for i in range(1, int(rng.Count) + 1)]
    except Exception:
        return []


def _unify_set_nonpic(sh, w, h) -> None:
    """非图片元素：直接设外框宽高（先临时解锁纵横比，设回 -1 交还普通状态）。"""
    try:
        sh.LockAspectRatio = 0
    except Exception:
        pass
    sh.Width = float(w)
    sh.Height = float(h)
    try:
        sh.LockAspectRatio = -1
    except Exception:
        pass


def unify_size(base: str = "largest", mode: str = "both") -> dict:
    """功能区「统一大小」：当前选中的任意元素（图片 / 文本框 / 形状 / 组合…）
    统一到基准元素的宽高。

    mode=both：图片按原有逻辑居中裁切填满基准框（不变形）；非图片直接设宽高。
    mode=width：宽度对齐基准，高度按各自当前比例缩放（图片与其它元素一致）。
    mode=height：高度对齐基准，宽度按各自当前比例缩放。
    基准：largest / smallest / first（按选中形状的先后）。
    """
    app = wps_layout.connect()
    pres, slide = wps_layout.active_slide(app)
    if is_locked(pres, slide):
        raise WpsError("这一页的位置已经锁定，先点一下「解锁」，再统一大小。")
    els = selection_elements(app)
    if len(els) < 2:
        raise WpsError("没选中足够的元素。\n先在页面上按住 Ctrl 多选至少两个元素"
                       "（图片、文本框、形状、组合都可以），再按「统一大小」。")
    base = (base or "largest").lower()
    if base == "first":
        ref = els[0]
    elif base == "smallest":
        ref = min(els, key=lambda s: float(s.Width) * float(s.Height))
    else:
        base = "largest"
        ref = max(els, key=lambda s: float(s.Width) * float(s.Height))
    ref_w, ref_h = float(ref.Width), float(ref.Height)
    mode = (mode or "both").lower()
    if mode not in ("both", "width", "height"):
        mode = "both"

    # 整份撤销记录（给「撤销排版」用）——图片带 crop，其它元素只有几何/旋转。
    before = [(wps_layout._name_of(e), _read_full(e)) for e in els]
    measured = []
    cropped = 0
    pics = 0
    target_ratio = ref_w / ref_h if ref_h else 1.0
    for e in els:
        try:
            cur_w, cur_h = float(e.Width), float(e.Height)
        except Exception as exc:
            raise WpsError("读元素大小失败：%s" % exc) from exc
        ispic = _is_picture(e)
        crop = None
        did = False
        if mode == "width":
            factor = ref_w / cur_w if cur_w > 0 else 1.0
            nw, nh = ref_w, cur_h * factor
        elif mode == "height":
            factor = ref_h / cur_h if cur_h > 0 else 1.0
            nw, nh = cur_w * factor, ref_h
        else:
            nw, nh = ref_w, ref_h
        if ispic:
            pics += 1
            try:
                pf = e.PictureFormat
                cur_crop = [float(pf.CropLeft), float(pf.CropRight),
                            float(pf.CropTop), float(pf.CropBottom)]
            except Exception as exc:
                raise WpsError("读图片参数失败：%s" % exc) from exc
            if mode == "both":
                try:
                    r_vis = wps_layout.shape_ratio(e)
                except Exception:
                    r_vis = (cur_w / cur_h) if cur_h else 1.0
                extra = _extra_crop_for(r_vis, target_ratio)
                crop = wps_layout.compose_crop(cur_crop, extra)
                did = any(extra.values())
                cropped += 1 if did else 0
            else:
                crop = cur_crop
        measured.append((e, float(e.Left), float(e.Top), nw, nh, crop, did, ispic))

    for (e, left, top, nw, nh, crop, _did, ispic) in measured:
        try:
            if ispic:
                wps_layout.apply_box(e, left, top, nw, nh, crop)
            else:
                _unify_set_nonpic(e, nw, nh)
        except Exception as exc:
            raise WpsError("统一大小时写元素失败：%s" % exc) from exc

    # 记进本页的撤销栈；kind=size_elements 的 items 是 _read_full 记录（dict）。
    wps_layout._remember(dict(_doc_info(pres, slide), items=before, kind="size_elements"))
    rep = {"count": len(els), "base_width_pt": round(ref_w, 2),
           "base_height_pt": round(ref_h, 2), "mode": mode, "base": base,
           "cropped": cropped, "pictures": pics, "others": len(els) - pics}
    rep["msg"] = ("已把 %d 个元素统一成 %.1f × %.1f pt%s"
                  % (rep["count"], rep["base_width_pt"], rep["base_height_pt"],
                     ("，其中 %d 张图片做了居中裁切" % rep["cropped"]) if rep["cropped"] else ""))
    return rep
