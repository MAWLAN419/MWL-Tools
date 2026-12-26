"""photo_wall / shared photo source loader (EXIF-aware).

Why this exists
---------------
Phone photos usually store the display rotation in EXIF Orientation (tag 274)
instead of physically rotating pixels. A 5712x4284 JPEG can therefore be a
PORTRAIT photo on screen. Reading ``Image.size`` alone gives a wrong aspect
ratio AND a sideways preview. This module normalises orientation in one place
so F1 (preview) and F2 (pptx export) agree on the same geometry.

F2 note: PowerPoint's handling of EXIF rotation is inconsistent, and
python-pptx ``crop_*`` values must refer to the same orientation as the
preview. For any photo with ``rotated=True``, F2 must bake the rotation into
a temp JPEG (using ``load_display``) before calling ``add_picture``.
"""
from __future__ import annotations

import io
import random
import secrets
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image, ImageOps

from layout_engine import Photo

IMAGE_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".gif", ".tif", ".tiff"}
ROTATED_90 = (5, 6, 7, 8)  # orientation values that swap width and height
DISPLAY_EDGE = 1200  # cached working copy; plenty for a <=900px thumbnail


@dataclass
class PhotoMeta:
    """Per-file facts that layout_engine.Photo does not need but F2 does."""
    id: int
    name: str
    path: str
    file_w: int
    file_h: int
    disp_w: int
    disp_h: int
    orientation: int
    rotated: bool
    ratio: float
    size_mb: float


def read_meta(path: Path, pid: int) -> Optional[PhotoMeta]:
    """Header-only read: no full decode, so 33 x 5MB photos stay fast."""
    try:
        with Image.open(path) as im:
            fw, fh = im.size
            try:
                orientation = int(im.getexif().get(274) or 1)
            except Exception:
                orientation = 1
        rotated = orientation in ROTATED_90
        dw, dh = (fh, fw) if rotated else (fw, fh)
        if dw <= 0 or dh <= 0:
            return None
        return PhotoMeta(
            id=pid, name=path.name, path=str(path),
            file_w=fw, file_h=fh, disp_w=dw, disp_h=dh,
            orientation=orientation, rotated=rotated,
            ratio=dw / dh,
            size_mb=round(path.stat().st_size / 1048576, 2),
        )
    except Exception as exc:
        print("[photo_source] skip %s: %s" % (path.name, exc))
        return None


def _list_images(folder: Path) -> List[Path]:
    if not folder.exists() or not folder.is_dir():
        return []
    return sorted(p for p in folder.iterdir()
                  if p.is_file() and p.suffix.lower() in IMAGE_EXT)


def collect(source_dir: str, input_dir: Path, demo_dir: Path,
            limit: int = 0, seed: Optional[int] = None,
            stratified: bool = False) -> Tuple[List[Photo], List[PhotoMeta], dict]:
    """Resolve a photo set without ever writing to the source folder.

    Priority: explicit source_dir -> project input/ -> generated demo/.
    ``limit`` draws a genuinely RANDOM sample. With seed=None a fresh seed is
    generated each run, so double-clicking the launcher shows a new set every
    time; pass --seed N to reproduce one. ``stratified`` guarantees the
    minority ratio buckets (e.g. the 3 portrait photos) are represented,
    which is useful for stress-testing mixed landscape/portrait sets.
    """
    candidates: List[Tuple[str, Path]] = []
    if source_dir:
        p = Path(source_dir)
        candidates.append(("external", p))
    candidates.append(("input", input_dir))
    candidates.append(("demo", demo_dir))

    chosen_kind, chosen_dir, files = "", None, []
    for kind, folder in candidates:
        if kind == "demo":
            from make_demo import ensure_demo
            files = ensure_demo(folder)
            if files:
                chosen_kind, chosen_dir = kind, folder
                break
            continue
        files = _list_images(folder)
        if files:
            chosen_kind, chosen_dir = kind, folder
            break

    if not files:
        raise RuntimeError("no images found in any source folder")

    all_metas: List[PhotoMeta] = []
    for f in files:
        m = read_meta(f, len(all_metas))
        if m is not None:
            all_metas.append(m)
    total = len(all_metas)

    sampled = 0 < limit < total
    eff_seed = seed
    picked_idx: List[int] = []
    if sampled:
        if eff_seed is None:
            eff_seed = secrets.randbelow(2_000_000_000)
        rng = random.Random(eff_seed)
        if stratified:
            buckets: Dict[str, List[int]] = {}
            for i, m in enumerate(all_metas):
                buckets.setdefault("%.3f" % m.ratio, []).append(i)
            picked: List[int] = []
            # Minority buckets first, so portrait photos cannot be skipped.
            for key in sorted(buckets, key=lambda k: len(buckets[k])):
                grp = buckets[key]
                quota = max(1, round(limit * len(grp) / total))
                picked.extend(rng.sample(grp, min(len(grp), quota)))
            if len(picked) > limit:
                picked = rng.sample(picked, limit)
            elif len(picked) < limit:
                used = set(picked)
                rest = [i for i in range(total) if i not in used]
                picked.extend(rng.sample(rest, limit - len(picked)))
            picked_idx = sorted(picked)
        else:
            picked_idx = sorted(rng.sample(range(total), limit))
        all_metas = [all_metas[i] for i in picked_idx]

    # Re-number after sampling so Photo.id and PhotoMeta.id stay aligned.
    for i, m in enumerate(all_metas):
        m.id = i
    metas = all_metas

    photos = [
        Photo(id=m.id, name=m.name, path=m.path, ratio=m.ratio,
              w_px=m.disp_w, h_px=m.disp_h)
        for m in metas
    ]
    hist: Dict[str, int] = {}
    for m in metas:
        key = "%.4f" % m.ratio
        hist[key] = hist.get(key, 0) + 1
    info = {
        "source_kind": chosen_kind,
        "source_dir": str(chosen_dir),
        "total_available": total,
        "used": len(photos),
        "exif_rotated": sum(1 for m in metas if m.rotated),
        "ratio_hist": dict(sorted(hist.items(), key=lambda kv: -kv[1])),
        "total_mb": round(sum(m.size_mb for m in metas), 1),
        "sampled": sampled,
        "seed": eff_seed,
        "stratified": stratified,
        "limit": limit,
        "picked_idx": picked_idx,
    }
    return photos, metas, info


def load_display(path: str, cache: Dict[str, Image.Image],
                 max_edge: int = DISPLAY_EDGE) -> Image.Image:
    """Return an orientation-corrected RGB working copy, cached per file.

    ``Image.draft`` asks the JPEG decoder for a DCT-scaled decode, which is
    dramatically faster than decoding 5712x4284 and shrinking afterwards.
    """
    key = str(path)
    if key in cache:
        return cache[key]
    with Image.open(path) as src:
        try:
            src.draft("RGB", (max_edge, max_edge))
        except Exception:
            pass
        im = ImageOps.exif_transpose(src).convert("RGB")
    im.thumbnail((max_edge, max_edge), Image.LANCZOS)
    cache[key] = im
    return im
