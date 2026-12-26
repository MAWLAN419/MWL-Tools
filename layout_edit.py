"""
photo_wall / manual editing of a solved layout.

The solver in ``layout_engine`` produces a Layout where every photo is bound
to a SLOT: a rectangle (x, y, w, h) fixed by the row partition. Manual
editing keeps that slot geometry untouched and only changes WHICH photo sits
in which slot.

Why this matters: the user's two hard requirements are (a) a uniform gap and
(b) a flush fit to the given rectangle. Both are properties of the slot
geometry, not of the photos. If a swap also re-solved the partition, the gap
and the flush fit could drift. Here they cannot: the row's total width and
the row heights stay exactly where the solver left them, so gap and flush
error do not move at all.

What DOES change after a swap is the STRETCH. Two photos with different
aspect ratios cannot both fill the same slots without either stretching or
cropping. The rule stays the same as the solver's:

    a slot of size (w, h) shows a source of ratio r as ratio r / s,
    where s is the row's scale.

After a manual edit each row is re-fitted like this:

    A      = W - (k-1)*g                 <- unchanged, gap preserved
    w_i    = A * r_i / sum(r_j)          <- widths re-fitted, exact fill
    h_slot = the solver's row height     <- unchanged, flush fit preserved
    shown_ratio_i = w_i / h_slot
    delta_row = shown_ratio_i / r_i - 1  <- uniform within the row

Because the widths must sum to A and the height is fixed, only ONE of the
two can be exact; the row's height carries the distortion. If |delta_row|
exceeds eps the distortion becomes a centred crop instead of a stretch, and
the UI shows the usual red "裁 x%" badge.

Because the row heights are untouched, the total height stays exactly
H = sum(row heights) + (m-1)*g, so the vertical flush fit survives too.

Pure standard library.
"""
from __future__ import annotations

import copy
from typing import Dict, List, Tuple

from layout_engine import Cell, Layout, Photo


SIDES = ("left", "right", "top", "bottom")


class EditError(RuntimeError):
    """Raised for an impossible manual edit."""


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _clone(lay: Layout) -> Layout:
    """Deep copy, snapshotting the solver's cells on the first edit.

    The snapshot lives in a non-dataclass attribute, so ``asdict`` (used to
    serialise the layout for the exporter) ignores it.
    """
    out = copy.deepcopy(lay)
    if getattr(out, "_original_cells", None) is None:
        out._original_cells = copy.deepcopy(lay.cells)
    return out


def _crop_for(shown_ratio: float, src_ratio: float) -> Dict[str, float]:
    """Centred crop turning a source of ``src_ratio`` into ``shown_ratio``.

    Fractions of the source image, the same convention python-pptx's
    crop_left / crop_right / crop_top / crop_bottom use.

    A cropped source keeps (1-l-r) of its width and (1-t-b) of its height,
    so  cropped_ratio = src_ratio * (1-l-r) / (1-t-b).
    """
    if src_ratio <= 0:
        return {s: 0.0 for s in SIDES}
    if shown_ratio < src_ratio:
        # Need a narrower image -> crop left/right.
        c = (1.0 - shown_ratio / src_ratio) / 2.0
        return {"left": c, "right": c, "top": 0.0, "bottom": 0.0}
    if shown_ratio > src_ratio:
        # Need a shorter image -> crop top/bottom.
        c = (1.0 - src_ratio / shown_ratio) / 2.0
        return {"left": 0.0, "right": 0.0, "top": c, "bottom": c}
    return {s: 0.0 for s in SIDES}


def _apply_row_widths(lay: Layout, row: int, W: float, g: float,
                      eps: float, x0: float = None) -> None:
    """Re-fit one row's photos into that row's slots.

    The row's total width stays W - (k-1)*g and the slot heights stay as the
    solver set them, so the uniform gap and the flush fit are preserved
    exactly. The resulting distortion is converted to a centred crop when it
    exceeds eps.

    ``x0`` is the row's left edge. It defaults to the row's current leftmost
    cell, which is right for a swap or a replacement (the row does not
    move). A removal must pass the ORIGINAL left edge, otherwise the row
    would keep starting where the deleted cell used to be.
    """
    cells = sorted([c for c in lay.cells if c.row == row], key=lambda c: c.x)
    k = len(cells)
    if k == 0:
        return
    A = W - (k - 1) * g
    if A <= 0:
        raise EditError("行宽不足：%d 张照片放不进 %.2f cm（间距 %.2f cm）"
                        % (k, W, g))
    sr = sum(c.src_ratio for c in cells)
    if sr <= 0:
        raise EditError("该行照片比例异常")
    if x0 is None:
        x0 = cells[0].x

    x = x0
    for c in cells:
        c.w = A * c.src_ratio / sr
        c.x = x
        x += c.w + g
    # The row occupies A of picture width plus (k-1) gaps of g, so it ends
    # at row_x0 + A + (k-1)*g == W. Absorb the rounding remainder into the
    # last cell so the row still ends exactly on the rectangle's right edge.
    last = cells[-1]
    drift = (x0 + A + (k - 1) * g) - (last.x + last.w)
    if abs(drift) > 1e-9:
        last.w += drift

    for c in cells:
        c.shown_ratio = (c.w / c.h) if c.h > 0 else c.src_ratio
        d = (c.shown_ratio / c.src_ratio - 1.0) if c.src_ratio > 0 else 0.0
        c.delta = d
        c.crop = _crop_for(c.shown_ratio, c.src_ratio)
        c.cropped = any(v > 1e-9 for v in c.crop.values())


def _refresh_metrics(lay: Layout) -> None:
    """Recompute the aggregate numbers the UI and the exporter show."""
    if not lay.cells:
        raise EditError("布局里已经没有照片")

    lay.check_w = max(c.x + c.w for c in lay.cells)
    lay.check_h = max(c.y + c.h for c in lay.cells)

    # After a manual edit each row carries its own scale, so the global
    # stretch no longer exists. Report the WORST row so the status line
    # stays meaningful.
    worst = max((abs(c.delta) for c in lay.cells), default=0.0)
    lay.max_delta = worst
    lay.delta = worst

    heights = []
    for r in sorted({c.row for c in lay.cells}):
        cells = [c for c in lay.cells if c.row == r]
        heights.append(max(c.h for c in cells))
    lay.row_heights = heights
    lay.rows = len(heights)
    lay.row_counts = [sum(1 for c in lay.cells if c.row == r)
                      for r in sorted({c.row for c in lay.cells})]
    lay.spread = (max(heights) / min(heights) - 1.0) if heights else 0.0
    lay.cropped_count = sum(1 for c in lay.cells if c.cropped)
    lay.crop_fallback = lay.cropped_count > 0
    lay.feasible = (lay.cropped_count == 0) and lay.spread <= 0.10
    lay.score = worst + 0.3 * lay.spread


def _relayout_rows(lay: Layout, W: float, g: float, eps: float) -> None:
    """Recompute every row's y positions from scratch (no drift)."""
    y = 0.0
    for r in sorted({c.row for c in lay.cells}):
        cells = [c for c in lay.cells if c.row == r]
        h = max(c.h for c in cells)
        for c in cells:
            c.y = y
        y += h + g


# --------------------------------------------------------------------------
# public editing operations
# --------------------------------------------------------------------------
def swap_cells(lay: Layout, i: int, j: int, W: float, g: float,
               eps: float = 0.05) -> Layout:
    """Exchange the photos in slots i and j.

    The slots keep their geometry; only the photo content changes. Both
    affected rows are re-fitted afterwards so each row still fills the
    rectangle exactly and the gap stays uniform.
    """
    n = len(lay.cells)
    if not (0 <= i < n and 0 <= j < n):
        raise EditError("格位序号越界")
    if i == j:
        return lay

    out = _clone(lay)
    a, b = out.cells[i], out.cells[j]
    a.photo_id, b.photo_id = b.photo_id, a.photo_id
    a.name, b.name = b.name, a.name
    a.path, b.path = b.path, a.path
    a.src_ratio, b.src_ratio = b.src_ratio, a.src_ratio

    for r in {a.row, b.row}:
        _apply_row_widths(out, r, W, g, eps)
    _refresh_metrics(out)
    return out


def replace_cell(lay: Layout, i: int, photo: Photo, W: float, g: float,
                 eps: float = 0.05) -> Layout:
    """Put a different photo into slot i."""
    n = len(lay.cells)
    if not (0 <= i < n):
        raise EditError("格位序号越界")
    out = _clone(lay)
    c = out.cells[i]
    c.photo_id = photo.id
    c.name = photo.name
    c.path = photo.path
    c.src_ratio = photo.ratio
    _apply_row_widths(out, c.row, W, g, eps)
    _refresh_metrics(out)
    return out


def remove_cell(lay: Layout, i: int, W: float, g: float,
                eps: float = 0.05) -> Layout:
    """Remove the photo in slot i and close the gap by re-fitting its row.

    The slot disappears; the row gets one slot fewer and the remaining
    photos are re-fitted to the same total width, so the uniform gap and the
    horizontal flush fit survive.

    When the row becomes empty it is dropped and the rows below move up by
    that row's height plus the gap, so the wall stays compact. The overall
    height then SHRINKS by one row: the wall no longer fills the rectangle
    vertically, and the status line reports the new height.
    """
    n = len(lay.cells)
    if not (0 <= i < n):
        raise EditError("格位序号越界")
    out = _clone(lay)
    victim = out.cells[i]
    row = victim.row
    # The row's LEFT EDGE must be captured before the removal: afterwards the
    # leftmost surviving cell no longer marks the row's start.
    row_x0 = min(c.x for c in out.cells if c.row == row)

    out.cells.pop(i)
    if not [c for c in out.cells if c.row == row]:
        # The row became empty: drop it and renumber the rows below.
        for c in out.cells:
            if c.row > row:
                c.row -= 1
        _relayout_rows(out, W, g, eps)
        for r in sorted({c.row for c in out.cells}):
            _apply_row_widths(out, r, W, g, eps, x0=0.0)
    else:
        _apply_row_widths(out, row, W, g, eps, x0=row_x0)
    _refresh_metrics(out)
    return out


def restore(lay: Layout) -> Layout:
    """Bring back the solver's original cells, discarding manual edits."""
    orig = getattr(lay, "_original_cells", None)
    if not orig:
        return lay
    out = _clone(lay)
    out.cells = copy.deepcopy(orig)
    _refresh_metrics(out)
    return out


def edited(lay: Layout) -> bool:
    """True when this layout differs from the solver's original."""
    orig = getattr(lay, "_original_cells", None)
    if not orig:
        return False
    if len(orig) != len(lay.cells):
        return True
    for a, b in zip(orig, lay.cells):
        if a.photo_id != b.photo_id:
            return True
    return False
