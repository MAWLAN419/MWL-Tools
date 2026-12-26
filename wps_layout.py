"""Reflow pictures that already live on a WPS Presentation slide.

This exists for one workflow, and it is deliberately the short one:

    1. insert all the photos straight into WPS Presentation
    2. select the pictures (or skip this — the whole slide is used)
    3. press the button / hotkey

There is no placeholder rectangle any more.  The wall fills exactly the area
the pictures already occupy — the bounding box of their frames — because that
footprint is where the user put them; making them draw a rectangle first was
asking the same question twice.

The pictures are moved, resized and cropped **in place**. They stay native
picture shapes, so they can still be dragged, resized and re-cropped
afterwards — no export, no re-import, no plugin to install.

WPS Presentation exposes a "Microsoft PowerPoint 12.0" compatible COM model.
Two quirks were measured on the real thing:

  * ``Shape.CropLeft`` does not exist; the crop lives on
    ``Shape.PictureFormat.CropLeft`` and is a RATIO of the source picture
    (negative values mean "extend", used by the fill fallback).
  * ``Shape.LockAspectRatio`` defaults to -1 (msoTrue). Setting a crop while
    it is locked makes WPS silently grow the frame (a 16:9 picture asked to
    fill 300x300 comes back 533x300), so every shape is unlocked first.
"""
from __future__ import annotations

import shutil
import tempfile
from dataclasses import dataclass, field
from itertools import count
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from layout_engine import Photo, solve

PT_PER_CM = 28.346456692913385        # 1 cm = 28.3465 pt (WPS slide units)

# Kept only to recognise (and ignore) the rectangle older versions asked for.
LEGACY_AREA = "PHOTO_AREA"
DEFAULT_GAP_CM = 0.25

# MsoShapeType
MSO_PICTURE = 13
MSO_LINKED_PICTURE = 11
MSO_GROUP = 6
# PpSelectionType
PP_SELECTION_SHAPES = 2


class WpsError(RuntimeError):
    """A problem the user can fix: WPS closed, no area, no pictures, ..."""


# The COM model exposes no Undo, and one re-layout touches every picture, so
# the previous geometry is kept in memory to make the change reversible
# within the current session.
#
# 快照里**只存数据**（文档路径 / 页码 / 形状名 / 几何），不存 COM 对象。
# 原因：HTTP 桥每个请求跑在新线程里，`_com()` 进去 CoInitialize、出来
# CoUninitialize —— 上一个请求拿到的形状指针换个单元再用就会失败，表现就是
# "还原失败：图片可能已被删除或文档已关闭"。数据是安全的，撤销时按名字
# 重新取一次形状即可。
#
# 1.2.5 起：**按页**保存，每页一个撤销栈。
#
#   _UNDO_STACKS[(文档路径, 页标识)] = [快照, 快照, ...]   # 后进先出
#   快照 = {"doc": 文档路径, "slide": 页码, "slide_id": SlideID,
#           "items": [(形状名, 几何), ...]}
#
# 撤销时只看**当前正在编辑的那一页**：
#   * 这一页排过 → 弹出本页最近一条快照，只把本页的图放回去；
#   * 这一页没排过 → 明确说"本页没有可撤销的记录"，不会去动别页；
#   * 同一页排了多次 → 每按一次往回归一次，最多 UNDO_DEPTH 次。
#
# 以前是全局只有一条 _UNDO，后一次排版会把它顶掉；而且不管你当前在看哪一页，
# 按撤销都会去还原"最后一次排版的那一页"——可能根本不是眼前这页。
UNDO_DEPTH = 10
_UNDO_STACKS: Dict[tuple, List[dict]] = {}


def _stack_key(doc: str, slide_id: int, slide_index: int) -> tuple:
    """(文档路径, 页标识)。有 SlideID 用 SlideID（页序变了也不怕），
    没有就退回页码（用负数避免和 SlideID 撞车）。"""
    doc = str(doc or "")
    if slide_id:
        return (doc, int(slide_id))
    return (doc, -int(slide_index or 1))


def _slide_id_of(slide) -> int:
    try:
        return int(getattr(slide, "SlideID", 0) or 0)
    except Exception:
        return 0


def _slide_index_of(slide) -> int:
    try:
        return int(getattr(slide, "SlideIndex", 0) or 0)
    except Exception:
        return 0


def _remember(snap: dict) -> None:
    """把一次成功排版的快照压进**这一页**的撤销栈。"""
    key = _stack_key(snap.get("doc", ""), int(snap.get("slide_id") or 0),
                     int(snap.get("slide") or 0))
    stack = _UNDO_STACKS.setdefault(key, [])
    stack.append(snap)
    if len(stack) > UNDO_DEPTH:
        del stack[:len(stack) - UNDO_DEPTH]

# exported_size() 在同一次 run() 里共用一个临时目录，文件名用序号区分
_PROBE_SEQ = count(1)


def _doc_key(pres) -> str:
    try:
        return str(pres.FullName or pres.Name or "")
    except Exception:
        return ""


def _short(path: str) -> str:
    return path.replace("/", "\\").rsplit("\\", 1)[-1] or path or "（未命名）"


def _read_box(shape) -> tuple:
    pf = shape.PictureFormat
    return (float(shape.Left), float(shape.Top),
            float(shape.Width), float(shape.Height),
            float(pf.CropLeft), float(pf.CropRight),
            float(pf.CropTop), float(pf.CropBottom),
            float(shape.LockAspectRatio))


def _write_box(shape, box: tuple) -> None:
    left, top, w, h, cl, cr, ct, cb, lock = box
    shape.LockAspectRatio = 0
    shape.Left = left
    shape.Top = top
    shape.Width = w
    shape.Height = h
    pf = shape.PictureFormat
    pf.CropLeft, pf.CropRight = cl, cr
    pf.CropTop, pf.CropBottom = ct, cb
    try:
        shape.LockAspectRatio = lock
    except Exception:
        pass


def _shapes_by_name(slide) -> dict:
    out = {}
    try:
        shapes = slide.Shapes
        for i in range(1, int(shapes.Count) + 1):
            sh = shapes.Item(i)
            out.setdefault(_name_of(sh), []).append(sh)
    except Exception:
        pass
    return out


def _refuse_if_locked(pres, slide) -> None:
    """这一页有被「锁定」的对象时，任何会改几何的操作都先拒绝。"""
    try:
        import wps_protect
    except Exception:
        return
    if wps_protect.is_locked(pres, slide):
        raise WpsError(
            "这一页的位置已经锁定。\n"
            "先点一下功能区里的「解锁」，再操作。")


def undo_last() -> int:
    """撤销**当前正在编辑的这一页**最近一次排版。别的页一律不动。

    快照里只有名字和几何；形状是**现在**从这一页重新取的，所以在新的 COM
    单元里调用也没问题（这正是以前"撤销总是失败"的原因）。
    同一页排过多次时，每按一次往回归一次；栈空了就明确说"本页没有记录"。
    """
    app = connect()
    pres, slide = active_slide(app)
    _refuse_if_locked(pres, slide)
    doc = _doc_key(pres)
    key = _stack_key(doc, _slide_id_of(slide), _slide_index_of(slide))
    stack = _UNDO_STACKS.get(key) or []
    if not stack:
        others = sum(len(v) for k, v in _UNDO_STACKS.items()
                     if v and k[0] == doc and k != key)
        msg = ("这一页没有可撤销的排版记录。\n"
               "撤销只作用于当前这一页，不会动别的页。")
        if others:
            msg += "\n（其他页还有 %d 条记录，切到那一页再按「撤销排版」。）" % others
        msg += "\n也可以直接在 WPS 里按 Ctrl+Z。"
        raise WpsError(msg)

    snap = stack[-1]
    pool = _shapes_by_name(slide)
    size_elements = (snap.get("kind") == "size_elements")
    done = 0
    failed = 0
    missing = []
    for name, box in reversed(snap.get("items") or []):
        bucket = pool.get(name) or []
        shape = bucket.pop() if bucket else None
        if shape is None:
            failed += 1
            missing.append(name)
            continue
        try:
            if size_elements:
                import wps_protect
                wps_protect._write_full(shape, box)
            else:
                _write_box(shape, box)
            done += 1
        except Exception:
            failed += 1
            missing.append(name)

    if failed and not done:
        # 一张都没还原成功：留着这条记录，等用户把页找回来还能再按一次
        raise WpsError(
            "还原失败：这一页上找不到原来的图片（可能被删除、换了名，或者被做成组合）。\n"
            "也可以在 WPS 里直接按 Ctrl+Z。")
    stack.pop()
    if not stack:
        _UNDO_STACKS.pop(key, None)
    if failed:
        # 部分还原也要说清楚，不能假装全好了
        raise WpsError("部分还原：%d 张已放回，%d 张找不到（%s）。"
                       % (done, failed, "、".join(missing[:5])))
    return done


@dataclass
class Report:
    count: int
    rows: int
    source: str                 # "selection" | "slide"
    area: Tuple[float, float, float, float]
    cropped: int
    candidates: int
    gap_pt: float
    ratio_spread: float
    warnings: List[str] = field(default_factory=list)


# --------------------------------------------------------------------- COM

def connect():
    """Attach to the *running* WPS Presentation instance.

    GetActiveObject (not Dispatch) on purpose: Dispatch would start a second
    WPS and the user would be looking at the wrong window.
    """
    try:
        import win32com.client as win32
    except ImportError as exc:                      # pragma: no cover
        raise WpsError("缺少 pywin32，先在命令行执行：pip install pywin32") from exc
    try:
        return win32.GetActiveObject("KWPP.Application")
    except Exception as exc:
        raise WpsError(
            "没有找到正在运行的 WPS 演示。\n"
            "请先打开 WPS 演示并打开一份 .pptx，再试一次。") from exc


def active_slide(app):
    """(presentation, slide) of the window the user is looking at."""
    try:
        pres = app.ActivePresentation
    except Exception as exc:
        raise WpsError("WPS 里没有打开的演示文稿。") from exc
    try:
        return pres, app.ActiveWindow.View.Slide
    except Exception as exc:
        raise WpsError("读不到当前幻灯片，请点一下幻灯片区域再试。") from exc


def _name_of(shape) -> str:
    try:
        return str(shape.Name or "")
    except Exception:
        return ""


def find_area(slide, name: str = LEGACY_AREA):
    """The old PHOTO_AREA rectangle, or None.

    Nothing depends on it any more — the layout area is the pictures' own
    bounding box.  This is kept so a slide written by an older version gets a
    one-line "you can delete that rectangle now" hint instead of silence.
    """
    wanted = str(name or LEGACY_AREA).strip().upper()
    try:
        shapes = slide.Shapes
        for i in range(1, shapes.Count + 1):
            sh = shapes.Item(i)
            if _name_of(sh).strip().upper() == wanted:
                return sh
    except Exception as exc:
        raise WpsError("遍历幻灯片形状失败：%s" % exc) from exc
    return None


def _is_picture(shape) -> bool:
    try:
        return int(shape.Type) in (MSO_PICTURE, MSO_LINKED_PICTURE)
    except Exception:
        return False


def _pictures(shapes) -> List:
    """Top-level picture shapes only.

    Pictures inside a group report coordinates relative to the group, which
    would silently misplace them; the caller tells the user to ungroup.
    """
    out = []
    try:
        count = shapes.Count
        for i in range(1, count + 1):
            sh = shapes.Item(i)
            if _is_picture(sh):
                out.append(sh)
    except Exception as exc:
        raise WpsError("读取形状失败：%s" % exc) from exc
    return out


def shape_ratio(shape, tmpdir: Optional[Path] = None) -> float:
    """可见内容的宽高比（已经扣掉用户自己做过的裁剪）。

    实测（WPS 12.1.0.18608，2026-12-14）：

      * 没裁过的图：``Shape.Export`` 给的是**原始像素** —— 3:4 的图放进
        4:3 的框，导出仍是 900x1200。
      * 裁过的图：``Shape.Export`` 给的是**按外框渲染**的位图 —— 300x225pt
        的框裁掉左右各 25% 后，导出 625x469（= 框的尺寸，不是原图）。

    两种情况导出的比例都等于"现在看得见的那块内容"的天然比例（前提是框没被
    单独拉变形），而排版要的正是这个 —— 不是原图比例。以前这里把"原图比例"
    当成了语义，裁过的图喂进去就按整张原图去算，再把绝对裁剪值写回去，
    用户裁掉的部分就被"展开"了。
    """
    size = exported_size(shape, tmpdir)
    if size:
        w, h = size
        if w > 0 and h > 0:
            return w / h
    # 导出失败（链接图、格式不支持…）：退回外框比例 —— 对裁过的图来说，
    # 外框就是可见内容的比例。
    try:
        w = float(shape.Width)
        h = float(shape.Height)
    except Exception:
        return 1.0
    if w > 0 and h > 0:
        return w / h
    return 1.0


def exported_size(shape, tmpdir: Optional[Path] = None) -> Optional[Tuple[int, int]]:
    """(width_px, height_px) of the embedded picture, or None.

    Shape.Export writes the original picture (not the stretched frame), which
    is the only way the COM model exposes the real pixel size of an embedded
    image. JPG keeps the temporary file small; only the dimensions matter.

    传 tmpdir 时，一次 run() 的 N 张图共用一个临时目录：以前每张图都要
    mkdtemp + rmtree 一次（30 张就是 60 次目录操作）。
    """
    try:
        from PIL import Image
    except ImportError:                                 # pragma: no cover
        return None
    own = tmpdir is None
    folder = Path(tempfile.mkdtemp(prefix="pw_wps_")) if own else Path(tmpdir)
    target = folder / ("probe_%d.jpg" % next(_PROBE_SEQ))
    try:
        shape.Export(str(target), 1)        # 1 = ppShapeFormatJPG
        if not target.exists() or target.stat().st_size == 0:
            return None
        with Image.open(target) as im:
            return int(im.width), int(im.height)
    except Exception:
        return None
    finally:
        if own:
            shutil.rmtree(folder, ignore_errors=True)
        else:
            try:
                target.unlink()
            except OSError:
                pass


def apply_box(shape, left: float, top: float, w: float, h: float,
              crop: dict) -> None:
    """Place one picture and crop it to fill the cell without distortion."""
    # Unlock BEFORE sizing: with LockAspectRatio = -1 WPS keeps the content
    # ratio by growing the frame, which is not what a fixed grid wants.
    try:
        shape.LockAspectRatio = 0
    except Exception:
        pass
    shape.Left = float(left)
    shape.Top = float(top)
    shape.Width = float(w)
    shape.Height = float(h)
    try:
        pf = shape.PictureFormat
        pf.CropLeft = float(crop.get("left", 0.0))
        pf.CropRight = float(crop.get("right", 0.0))
        pf.CropTop = float(crop.get("top", 0.0))
        pf.CropBottom = float(crop.get("bottom", 0.0))
    except Exception as exc:
        raise WpsError("设置裁切失败：%s" % exc) from exc
    try:
        shape.LockAspectRatio = -1          # hand the shape back "normal"
    except Exception:
        pass


def compose_crop(base, extra: dict) -> dict:
    """把「相对可见区域」的裁剪换算成「相对原图」的绝对裁剪值。

    WPS / PowerPoint 的 ``PictureFormat.CropLeft`` … 都是**整张原图**的比例。
    用户先裁过一次以后，看得见的已经是原图的一块子矩形
    ``[cl, 1-cr] × [ct, 1-cb]``。排版再要往里裁 ``extra``（相对可见区域的
    比例）时，必须叠在原裁剪上：

        cl' = cl + extra.left  * (1 - cl - cr)
        cr' = cr + extra.right * (1 - cl - cr)
        ct' = ct + extra.top   * (1 - ct - cb)
        cb' = cb + extra.bottom* (1 - ct - cb)

    ``extra`` 全 0（排版不需要再裁）时，结果就是原裁剪原样不动 —— 不会再
    把用户裁过的照片"展开"。
    """
    cl, cr, ct, cb = [float(x) for x in base]
    vis_w = max(1e-6, 1.0 - cl - cr)
    vis_h = max(1e-6, 1.0 - ct - cb)
    return {"left": cl + float(extra.get("left", 0.0)) * vis_w,
            "right": cr + float(extra.get("right", 0.0)) * vis_w,
            "top": ct + float(extra.get("top", 0.0)) * vis_h,
            "bottom": cb + float(extra.get("bottom", 0.0)) * vis_h}


# -------------------------------------------------------------------- main

def collect(app, slide, use_selection: bool = True
            ) -> Tuple[List, str]:
    """Pictures to lay out, plus where they came from."""
    if use_selection:
        try:
            sel = app.ActiveWindow.Selection
            if int(sel.Type) == PP_SELECTION_SHAPES:
                picked = [p for p in _pictures(sel.ShapeRange)
                          if _name_of(p).upper() != LEGACY_AREA]
                if picked:
                    return picked, "selection"
        except Exception:
            pass
    everything = [p for p in _pictures(slide.Shapes)
                  if _name_of(p).upper() != LEGACY_AREA]
    return everything, "slide"


def bounds_of(pics) -> Tuple[float, float, float, float]:
    """Union of the pictures' frames: (left, top, width, height), in pt.

    This is the layout area.  The photos already sit somewhere on the slide,
    so their footprint *is* the wall: nothing extra to draw, and the result
    never jumps to a different corner of the page than the one the user was
    looking at.  Pulling one picture out and away enlarges the wall, which is
    the natural way to say "the wall should be this big".
    """
    left = top = float("inf")
    right = bottom = float("-inf")
    for sh in pics:
        try:
            l = float(sh.Left)
            t = float(sh.Top)
            w = float(sh.Width)
            h = float(sh.Height)
        except Exception as exc:
            raise WpsError("读不到图片的位置和大小：%s" % exc) from exc
        left = min(left, l)
        top = min(top, t)
        right = max(right, l + w)
        bottom = max(bottom, t + h)
    if not pics or right <= left or bottom <= top:
        raise WpsError("图片的位置读不出来，先把它们挪到页面上再试。")
    return left, top, right - left, bottom - top


def group_warning(app, slide) -> str:
    """A short note when the slide has grouped pictures we cannot touch."""
    try:
        shapes = slide.Shapes
        for i in range(1, shapes.Count + 1):
            if int(shapes.Item(i).Type) == MSO_GROUP:
                return "页面里有组合，组合内的图片不会被排版；需要的话先取消组合。"
    except Exception:
        pass
    return ""


def run(gap_cm: float = DEFAULT_GAP_CM,
        eps: float = 0.05,
        max_spread: float = 0.10,
        max_per_row: int = 6,
        use_selection: bool = True,
        log=None) -> Report:
    """Lay the slide's pictures out inside their own bounding box."""
    say = log or (lambda *a, **k: None)
    app = connect()
    pres, slide = active_slide(app)
    _refuse_if_locked(pres, slide)
    warn: List[str] = []

    # Which file are we about to touch? Always say it out loud -- the whole
    # point of this feature is that the user's real deck is right there.
    doc = ""
    try:
        doc = str(pres.FullName or pres.Name)
    except Exception:
        doc = "（未命名）"
    page = ""
    try:
        page = " 第 %d 页" % int(app.ActiveWindow.View.Slide.SlideIndex)
    except Exception:
        pass
    say("目标：%s%s —— 排版不会自动保存文件" % (doc, page))

    pics, source = collect(app, slide, use_selection)
    if not pics:
        raise WpsError(
            "页面里没有可排版的图片。\n"
            "先把照片插进这一页，或者先选中几张图片再按一次。")

    if find_area(slide) is not None:
        msg = ("页面上的 %s 矩形已经不需要了：排版按图片自己的范围算，可以删掉它。"
               % LEGACY_AREA)
        say("提示：" + msg)
        warn.append(msg)

    rect = bounds_of(pics)
    if rect[2] <= 1 or rect[3] <= 1:
        raise WpsError(
            "这些图片几乎没占地方（%.1f × %.1f pt），先把它们摊开到照片墙该占的范围。"
            % (rect[2], rect[3]))

    note = group_warning(app, slide)
    if note:
        say(note)
        warn.append(note)

    tmpdir = Path(tempfile.mkdtemp(prefix="pw_wps_"))
    try:
        ratios = [shape_ratio(sh, tmpdir) for sh in pics]
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    photos = [Photo(id=i, name=_name_of(sh) or ("图片 %d" % (i + 1)),
                    path="", ratio=r)
              for i, (sh, r) in enumerate(zip(pics, ratios))]

    gap_pt = float(gap_cm) * PT_PER_CM
    try:
        candidates, all_layouts = solve(
            photos, rect[2], rect[3], gap_pt,
            eps=eps, max_spread=max_spread, max_per_row=max_per_row,
            top_k=1)
    except ValueError as exc:
        raise WpsError(
            "这 %d 张图片占的 %.0f × %.0f pt 范围排不下（间距 %.2f cm）：%s\n"
            "把图片摊开占更大的范围，或在参数里减小间距。"
            % (len(photos), rect[2], rect[3], gap_cm, exc)) from exc
    except RuntimeError as exc:
        raise WpsError("算不出排版：%s" % exc) from exc

    layout = candidates[0]
    say("WPS：%d 张照片，%d 行，%d 个候选，图片范围 %.0f×%.0f pt" % (
        len(pics), layout.rows, len(all_layouts), rect[2], rect[3]))

    snap = {"doc": _doc_key(pres),
            "slide": _slide_index_of(slide),
            "slide_id": _slide_id_of(slide),
            "items": []}
    touched = []            # [(shape, box)]：只给"排到一半失败"的当场回退用
    before_boxes = [None] * len(pics)
    for cell in layout.cells:
        sh = pics[cell.photo_id]
        try:
            box = _read_box(sh)
        except Exception:
            continue
        before_boxes[cell.photo_id] = box
        touched.append((sh, box))
        snap["items"].append((_name_of(sh), box))

    try:
        for cell in layout.cells:
            box = before_boxes[cell.photo_id]
            # cell.crop 是"相对可见内容"的新裁剪；用户之前裁过的部分要保留，
            # 所以叠在原裁剪上，而不是直接当绝对值写回去
            crop = cell.crop if box is None else compose_crop(box[4:8], cell.crop)
            apply_box(pics[cell.photo_id],
                      rect[0] + cell.x, rect[1] + cell.y,
                      cell.w, cell.h, crop)
    except Exception:
        # 排到一半失败：先把已经动过的图放回去，别在页面上留半页乱图
        for shape, box in reversed(touched):
            try:
                _write_box(shape, box)
            except Exception:
                pass
        raise

    # 成功了才记进"这一页"的撤销栈（失败回退的不算）
    _remember(snap)

    spread = 0.0
    if ratios:
        spread = max(ratios) / min(ratios) - 1.0
    return Report(count=len(pics), rows=layout.rows, source=source,
                  area=rect, cropped=layout.cropped_count,
                  candidates=len(all_layouts), gap_pt=gap_pt,
                  ratio_spread=spread, warnings=warn)
