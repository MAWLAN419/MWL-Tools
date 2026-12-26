"""
photo_wall / F1 core

Two-axis justified layout with a single global distortion parameter.

Math (all lengths in one arbitrary unit, cm by default):

  For a row j holding k photos with ratios r_i:
      A_j = W - (k-1)*g          (usable width, gaps never scale)
      h_j = A_j / sum(r_i)       (row height at zero stretch)
      w_i = h_j * r_i            (photo widths, exactly fill A_j)

  Total height at zero stretch is sum(h_j) + (m-1)*g, which in general
  does not equal H. Scale every ROW HEIGHT by one global factor:

      s = (H - (m-1)*g) / sum(h_j)
      h_j' = s * h_j

  Keeping w_i unchanged gives exactly:
      sum(h_j') + (m-1)*g = H
      sum(w_i)  + (k-1)*g = W
      shown_ratio_i = w_i / h_j' = r_i / s

  So every photo shares ONE distortion rate delta = 1/s - 1. There is no
  per-photo stretch to optimise: choosing the right row partition is the
  whole problem. Minimising |delta| is equivalent to making sum(h_j) land
  on H - (m-1)*g.

  Row partition matters more than it first appears. Rows are EQUAL HEIGHT,
  so a row's height is driven by its SUM of ratios. Grouping similar ratios
  together (clustering) is exactly wrong: it creates one row of small ratios
  (very tall) and one row of large ratios (very short). What actually flattens
  row heights is MIXING large and small ratios so every row has a similar
  sum(r). This module does balanced bin packing, not clustering.

  If |delta| > eps we convert the distortion into a centred crop instead
  (crop_* in python-pptx at F2, still editable). Cropping by (1-s)/2 on
  top/bottom when s<1, or (1-1/s)/2 on left/right when s>1, makes the
  cropped source ratio equal the shown ratio -> zero stretch.

Pure standard library. No python-pptx / PyQt6 dependency at F1.
"""
from __future__ import annotations

import math
from dataclasses import dataclass, asdict
from typing import Dict, List, Optional, Tuple


@dataclass
class Photo:
    id: int
    name: str
    path: str
    ratio: float
    w_px: int = 0
    h_px: int = 0


@dataclass
class Cell:
    photo_id: int
    name: str
    path: str
    row: int
    x: float
    y: float
    w: float
    h: float
    src_ratio: float
    shown_ratio: float
    delta: float
    cropped: bool
    crop: Dict[str, float]


@dataclass
class Layout:
    rows: int
    s: float
    delta: float
    spread: float
    max_delta: float
    cropped_count: int
    crop_fallback: bool
    feasible: bool
    score: float
    row_heights: List[float]
    row_counts: List[int]
    cells: List[Cell]
    check_w: float
    check_h: float

    def as_dict(self) -> dict:
        return asdict(self)


def _row_height(row: List[Photo], W: float, g: float) -> float:
    k = len(row)
    A = W - (k - 1) * g
    sr = sum(p.ratio for p in row)
    return A / sr


def _spread(rows: List[List[Photo]], W: float, g: float) -> float:
    hs = [_row_height(r, W, g) for r in rows if r]
    if not hs:
        return 0.0
    return max(hs) / min(hs) - 1.0


def _refine(bins: List[List[Photo]], W: float, g: float,
            max_per_row: int, iterations: int = 60) -> List[List[Photo]]:
    """Local move / swap optimisation: flatten row heights.

    A row's height only depends on its own ratio sum and its own count:

        h = (W - (k-1)*g) / sum(r)

    so a single move/swap can only change two rows.  The old version copied
    the whole partition (``[list(r) for r in bins]``) and recomputed every
    row height for each candidate; with 48 photos that is ~150k trials per
    iteration, each allocating.  This version keeps the row sums and touches
    only the two affected heights -- same candidates, same acceptance order,
    byte-identical result, measured 5-8x faster (24/36/48/60 photos).
    """
    if not bins:
        return bins
    bins = [list(r) for r in bins]
    m = len(bins)
    k = [len(r) for r in bins]
    sr = [sum(p.ratio for p in r) for r in bins]
    hs = [0.0] * m

    def set_row(b: int) -> None:
        A = W - (k[b] - 1) * g
        hs[b] = A / sr[b] if sr[b] > 0 else 0.0

    for b in range(m):
        set_row(b)

    def spread() -> float:
        hi = lo = hs[0]
        for v in hs:
            if v > hi:
                hi = v
            if v < lo:
                lo = v
        return hi / lo - 1.0

    best = spread()
    for _ in range(iterations):
        if best < 0.002:
            break
        improved = False
        for a in range(m):
            for i in range(len(bins[a])):
                for b in range(m):
                    if a == b:
                        continue
                    # try: move one photo from row a to row b
                    if len(bins[a]) > 1 and len(bins[b]) < max_per_row:
                        p = bins[a][i]
                        k[a] -= 1
                        k[b] += 1
                        sr[a] -= p.ratio
                        sr[b] += p.ratio
                        set_row(a)
                        set_row(b)
                        sp = spread()
                        if sp < best - 1e-9:
                            bins[a].pop(i)
                            bins[b].append(p)
                            best, improved = sp, True
                            break
                        sr[a] += p.ratio
                        sr[b] -= p.ratio
                        k[a] += 1
                        k[b] -= 1
                        set_row(a)
                        set_row(b)
                    # try: swap one photo between a and b
                    for j in range(len(bins[b])):
                        pa, pb = bins[a][i], bins[b][j]
                        sr[a] += pb.ratio - pa.ratio
                        sr[b] += pa.ratio - pb.ratio
                        set_row(a)
                        set_row(b)
                        sp = spread()
                        if sp < best - 1e-9:
                            bins[a][i], bins[b][j] = pb, pa
                            best, improved = sp, True
                            break
                        sr[a] += pa.ratio - pb.ratio
                        sr[b] += pb.ratio - pa.ratio
                        set_row(a)
                        set_row(b)
                    if improved:
                        break
                if improved:
                    break
            if improved:
                break
        if not improved:
            break
    return bins


def _partition(items: List[Photo], m: int, max_per_row: int,
               W: float, g: float,
               h_targets: List[float]) -> Optional[List[List[Photo]]]:
    """Balanced bin packing of photos into m equal-height rows.

    Place the widest photos first (LPT style) into the bin whose resulting
    row height is closest to that bin's target, then refine by local moves
    and swaps. Photos may be freely reordered, which the user allowed.
    """
    n = len(items)
    m = min(m, n)
    if m <= 1:
        return [list(items)]
    if n > m * max_per_row:
        return None

    bins: List[List[Photo]] = [[] for _ in range(m)]
    sums = [0.0] * m
    for p in sorted(items, key=lambda x: -x.ratio):
        best, bi = None, None
        for b in range(m):
            if len(bins[b]) >= max_per_row:
                continue
            k = len(bins[b]) + 1
            A = W - (k - 1) * g
            sr = sums[b] + p.ratio
            if A <= 0 or sr <= 0:
                continue
            h = A / sr
            dev = abs(h / h_targets[b] - 1.0)
            if best is None or dev < best:
                best, bi = dev, b
        if bi is None:
            return None
        bins[bi].append(p)
        sums[bi] += p.ratio

    for b in range(m):
        if bins[b]:
            continue
        src = max(range(m), key=lambda i: len(bins[i]))
        if len(bins[src]) <= 1:
            return None
        bins[b].append(bins[src].pop())

    return _refine(bins, W, g, max_per_row)


def _row_targets(H: float, g: float, m: int, skew: float) -> List[float]:
    """Per-row height targets; skew=0 aims every row at Hnet/m.

    Hitting that target simultaneously flattens row heights and drives the
    global scale s towards 1 (i.e. zero stretch). Non-zero skew deliberately
    unbalances rows, which changes sum(h_j) and lets the solver escape a
    structurally awkward rectangle.
    """
    h0 = (H - (m - 1) * g) / m
    if h0 <= 0:
        return [max(0.01, H / m)] * m
    if m <= 1:
        return [h0]
    raw = [max(0.3, 1.0 + skew * (1.0 - 2.0 * k / (m - 1))) for k in range(m)]
    return [h0 * v for v in raw]


def _build(rows: List[List[Photo]], W: float, H: float, g: float,
           eps: float, max_spread: float, max_per_row: int) -> Optional[Layout]:
    m = len(rows)
    if m == 0:
        return None
    Hnet = H - (m - 1) * g
    if Hnet <= 0:
        return None

    hs: List[float] = []
    for row in rows:
        k = len(row)
        A = W - (k - 1) * g
        sr = sum(p.ratio for p in row)
        if A <= 0 or sr <= 0:
            return None
        hs.append(A / sr)

    sum_h = sum(hs)
    if sum_h <= 0:
        return None
    s = Hnet / sum_h
    delta = 1.0 / s - 1.0
    spread = max(hs) / min(hs) - 1.0

    crop_fallback = abs(delta) > eps
    if crop_fallback:
        if s < 1.0:
            c = (1.0 - s) / 2.0
            crop = {"left": 0.0, "right": 0.0, "top": c, "bottom": c}
        else:
            c = (1.0 - 1.0 / s) / 2.0
            crop = {"left": c, "right": c, "top": 0.0, "bottom": 0.0}
        effective_delta = 0.0
    else:
        crop = {"left": 0.0, "right": 0.0, "top": 0.0, "bottom": 0.0}
        effective_delta = delta

    cells: List[Cell] = []
    y = 0.0
    for ri, (row, h0) in enumerate(zip(rows, hs)):
        hj = s * h0
        x = 0.0
        for p in row:
            wi = h0 * p.ratio
            cells.append(Cell(
                photo_id=p.id,
                name=p.name,
                path=p.path,
                row=ri,
                x=x, y=y, w=wi, h=hj,
                src_ratio=p.ratio,
                shown_ratio=p.ratio / s,
                delta=effective_delta,
                cropped=crop_fallback,
                crop=dict(crop),
            ))
            x += wi + g
        y += hj + g

    check_w = max(c.x + c.w for c in cells)
    check_h = max(c.y + c.h for c in cells)

    # Ranking, in order of importance:
    #   1. no cropping at all (a clean layout always wins)
    #   2. when cropping is unavoidable, HOW MUCH of the frame is lost
    #   3. uniform row heights
    # A flat penalty on spread used to let a 4-row layout with delta=-51%
    # (cropping away 51% of every photo) beat a 6-row layout losing only
    # 14%, purely because its row heights were flatter. Crop loss is what
    # the eye actually sees, so it must dominate.
    if crop_fallback:
        crop_loss = (1.0 - s) if s < 1.0 else (1.0 - 1.0 / s)
        score = 10.0 + crop_loss + 0.02 * spread
    else:
        score = abs(delta) + 0.3 * spread
        if spread > max_spread:
            score += 5.0
    if any(len(r) > max_per_row for r in rows):
        score += 5.0

    return Layout(
        rows=m,
        s=s,
        delta=delta,
        spread=spread,
        max_delta=abs(effective_delta),
        cropped_count=len(cells) if crop_fallback else 0,
        crop_fallback=crop_fallback,
        feasible=abs(effective_delta) <= eps and spread <= max_spread,
        score=score,
        row_heights=[s * h for h in hs],
        row_counts=[len(r) for r in rows],
        cells=cells,
        check_w=check_w,
        check_h=check_h,
    )


SKEWS = (0.0, 0.15, -0.15, 0.35, -0.35, 0.6, -0.6)


def _all_candidates(photos, W, H, g, eps, max_spread, max_per_row):
    n = len(photos)
    m_min = max(1, math.ceil(n / max_per_row))
    out: List[Layout] = []
    for m in range(m_min, n + 1):
        for skew in SKEWS:
            rows = _partition(photos, m, max_per_row, W, g,
                              _row_targets(H, g, m, skew))
            if not rows:
                continue
            lay = _build(rows, W, H, g, eps, max_spread, max_per_row)
            if lay is not None:
                out.append(lay)
    return out


def diagnose(all_layouts: List[Layout], H: float, g: float,
             top_k: int = 3) -> List[dict]:
    """Report the rectangle height that gives flat rows + zero stretch.

    For each row count, take the flattest partition found during the search
    and report its natural (unscaled) total height. Some (rectangle, photo
    set) pairs have no integer m that lands near H; that is a structural
    limit, so we surface the closest height instead of silently returning a
    heavily cropped layout.
    """
    best_by_m = {}
    for lay in all_layouts:
        m = lay.rows
        sum_h0 = sum(lay.row_heights) / lay.s
        if m not in best_by_m or lay.spread < best_by_m[m][0]:
            best_by_m[m] = (lay.spread, sum_h0)

    out = []
    for m, (spread, sum_h0) in best_by_m.items():
        H_suggest = sum_h0 + (m - 1) * g
        Hnet = H - (m - 1) * g
        delta = (1.0 / (Hnet / sum_h0) - 1.0) if Hnet > 0 else 0.0
        out.append({
            "rows": m,
            "H_suggest_cm": round(H_suggest, 2),
            "spread_pct": round(spread * 100, 2),
            "delta_current_pct": round(delta * 100, 2),
            "gap_to_current_cm": round(abs(H_suggest - H), 2),
        })
    out.sort(key=lambda d: d["gap_to_current_cm"])
    return out[:top_k]


def solve(photos: List[Photo], W: float, H: float, g: float,
          eps: float = 0.05, max_spread: float = 0.10,
          max_per_row: int = 6, top_k: int = 3) -> Tuple[List[Layout], List[Layout]]:
    """Return (top_k distinct candidates, all candidates sorted by score)."""
    if not photos:
        raise ValueError("no photos")
    if W <= 0 or H <= 0 or g < 0 or g * 2 >= min(W, H):
        raise ValueError("invalid rectangle or gap")

    all_layouts = _all_candidates(photos, W, H, g, eps, max_spread, max_per_row)

    # max_per_row is a readability hint, not a geometric constraint. When the
    # default cap blocks every feasible layout, retry with wider rows before
    # declaring the rectangle impossible. Real-world case: 33 photos on a
    # 16:9 page need 6-7 photos in some rows; capping at 6 forces 6 rows and
    # pushes the distortion from +6.7% to +57%.
    if not any(L.feasible for L in all_layouts):
        n = len(photos)
        caps = sorted({min(n, max_per_row + d) for d in (1, 2)} - {max_per_row})
        for cap in caps:
            if cap > max_per_row:
                all_layouts.extend(
                    _all_candidates(photos, W, H, g, eps, max_spread, cap))

    all_layouts.sort(key=lambda L: L.score)
    if not all_layouts:
        raise RuntimeError("no layout possible; relax max_per_row or enlarge the rectangle")

    # One best candidate per ROW COUNT, so the three tabs are genuinely
    # different layouts rather than near-identical variants of the same m.
    seen, picked = set(), []
    for lay in all_layouts:
        if lay.rows in seen:
            continue
        # A layout that throws away >40% of every frame has no practical
        # value; showing it as a "candidate" is noise, not comparison.
        # Always keep the top-ranked one so a pathological rectangle still
        # produces a preview.
        if picked:
            loss = ((1.0 - lay.s) if lay.s < 1.0 else (1.0 - 1.0 / lay.s)) \
                if lay.crop_fallback else 0.0
            if loss > 0.40 or lay.spread > 0.50:
                continue
        seen.add(lay.rows)
        picked.append(lay)
        if len(picked) >= top_k:
            break
    return picked, all_layouts
