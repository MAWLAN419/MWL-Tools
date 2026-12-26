"""
photo_wall / F2 - turn layout.json into an editable .pptx
=========================================================

Design rules carried over from F1 and the design review:

* One slide, 16:9 by default (12192000 x 6858000 EMU). Presentation() defaults
  to 4:3, so the page size MUST be set explicitly.
* Every photo is a separate <p:pic> inserted with add_picture(width=, height=).
  python-pptx stretches to fit when both are given, which is exactly the
  +/-5% global distortion F1 computed. Nothing is pre-flattened with Pillow:
  the photos stay individually selectable / replaceable / re-croppable in
  PowerPoint and survive copy-paste into another deck.
* Cropping uses the native crop_left/right/top/bottom (0..1 of the source
  frame), not a pre-cut bitmap, so the crop can be adjusted in PowerPoint.
* Straight rectangular edges ONLY. A rounded auto-shape clips the four
  corners of the photo away, so no prstGeom override is applied at all.
  This also matches the F1 browser preview, which has always been square.
* EXIF-rotated phone photos must be baked into a working JPEG first:
  PowerPoint's EXIF handling is inconsistent and crop_* must refer to the
  same orientation the preview used. Source folders are NEVER written to.
* The whole wall is scaled by ONE factor k when it does not fit the page.
  Uniform scaling keeps gaps strictly equal and preserves the distortion
  ratio (both w and h scale together).

Usage:
    py -3.12 export_pptx.py                       # out/layout.json -> out/photo_wall.pptx
    py -3.12 export_pptx.py --layout out/layout_rnd6fit.json --tag rnd6fit
    py -3.12 export_pptx.py --candidate 1 --marks --max-edge 0
    py -3.12 export_pptx.py --all-pages          # one slide per candidate
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path
from typing import Dict, List, Tuple

from lxml import etree
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

ROOT = Path(__file__).resolve().parent
CM = 360000  # EMU per centimetre
PAGE_16_9 = (12192000, 6858000)
PAGE_4_3 = (9144000, 6858000)

SIDES = ("left", "right", "top", "bottom")


# --------------------------------------------------------------------------
# working copies (EXIF rotation + optional downsampling)
# --------------------------------------------------------------------------
def prepare_images(metas: List[dict], work_dir: Path,
                   max_edge: int, quality: int) -> Tuple[Dict[int, str], dict]:
    """Return {photo_id: path-to-feed-add_picture}.

    Non-rotated photos with max_edge=0 are referenced in place (best fidelity,
    zero re-encode). Everything else gets a cached JPEG under out/_work/.
    """
    work_dir.mkdir(parents=True, exist_ok=True)
    paths: Dict[int, str] = {}
    baked = 0
    for m in metas:
        src = Path(m["path"])
        if not src.is_file():
            raise FileNotFoundError("source photo missing: %s" % src)
        need_bake = bool(m.get("rotated")) or max_edge > 0
        if not need_bake:
            paths[m["id"]] = str(src)
            continue
        digest = hashlib.md5(
            ("%s|%d|%d" % (src, max_edge, quality)).encode("utf-8")
        ).hexdigest()[:8]
        dst = work_dir / ("p%03d_e%d_q%d_%s.jpg" % (
            m["id"], max_edge, quality, digest))
        if not (dst.exists() and dst.stat().st_mtime >= src.stat().st_mtime):
            with Image.open(src) as raw:
                if max_edge > 0:
                    try:
                        raw.draft("RGB", (max_edge, max_edge))
                    except Exception:
                        pass
                im = ImageOps.exif_transpose(raw).convert("RGB")
            if max_edge > 0:
                im.thumbnail((max_edge, max_edge), Image.LANCZOS)
            im.save(dst, "JPEG", quality=quality, subsampling=0, optimize=True)
            baked += 1
        paths[m["id"]] = str(dst)
    return paths, {"baked": baked, "reused": len(metas) - baked,
                   "rotated": sum(1 for m in metas if m.get("rotated")),
                   "max_edge_px": max_edge, "work_dir": str(work_dir)}


# --------------------------------------------------------------------------
# OOXML helpers (python-pptx has no public API for these)
# --------------------------------------------------------------------------
def _set_alpha(shape, rgb: Tuple[int, int, int], alpha: int) -> None:
    """Solid fill with a transparency; alpha is opacity in 0..100000."""
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*rgb)
    try:
        solid = shape._element.spPr.find(qn("a:solidFill"))
        clr = solid.find(qn("a:srgbClr"))
        etree.SubElement(clr, qn("a:alpha"), val=str(alpha))
    except Exception:
        pass  # opaque fallback is still readable


def _style_picture(pic, opts) -> None:
    """Keep the default rectangular prstGeom; only add a hairline border.

    Overriding prstGeom with a rounded shape makes PowerPoint CLIP the
    picture, losing the four corners of the frame. The user asked for square
    edges everywhere, so the geometry is left exactly as add_picture made it.
    """
    if opts.border_pt > 0:
        pic.line.color.rgb = RGBColor.from_string(opts.border_color)
        pic.line.width = Pt(opts.border_pt)
    else:
        try:
            pic.line.fill.background()
        except Exception:
            pass


def _textbox(slide, l_cm: float, t_cm: float, w_cm: float, h_cm: float,
             text: str, font_pt: float, bg, alpha: int,
             fg=(255, 255, 255), align=PP_ALIGN.LEFT):
    if w_cm <= 0.05 or h_cm <= 0.05:
        return None
    box = slide.shapes.add_textbox(Emu(round(l_cm * CM)), Emu(round(t_cm * CM)),
                                   Emu(round(w_cm * CM)), Emu(round(h_cm * CM)))
    if bg is not None:
        _set_alpha(box, bg, alpha)
    try:
        box.line.fill.background()
    except Exception:
        pass
    tf = box.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = Emu(round(0.06 * CM))
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_pt)
    run.font.bold = True
    run.font.color.rgb = RGBColor(*fg)
    return box


def _caption_text(mode: str, idx: int, cell: dict) -> str:
    from caption import caption_text
    return caption_text(mode, idx, cell.get("name", ""))


def _crop_loss(cell: dict) -> float:
    c = cell.get("crop") or {}
    return max((c.get("top", 0) + c.get("bottom", 0)),
               (c.get("left", 0) + c.get("right", 0))) * 100.0


# --------------------------------------------------------------------------
# page geometry
# --------------------------------------------------------------------------
def page_geometry(rect_w: float, rect_h: float, opts):
    """Return (page_w_emu, page_h_emu, scale k, origin_x_cm, origin_y_cm)."""
    if opts.page_fit == "extend":
        pw = rect_w + 2 * opts.margin_cm
        ph = rect_h + 2 * opts.margin_cm
        return (Emu(round(pw * CM)), Emu(round(ph * CM)),
                1.0, opts.margin_cm, opts.margin_cm)

    base = PAGE_16_9 if opts.page == "16:9" else PAGE_4_3
    # Free-form page size from the style panel. Both values must be present;
    # otherwise the built-in 16:9 / 4:3 geometry is used unchanged, which is
    # what every earlier acceptance test measures.
    cw, ch = getattr(opts, "page_w_cm", None), getattr(opts, "page_h_cm", None)
    if cw and ch and float(cw) > 0 and float(ch) > 0:
        base = (Emu(round(float(cw) * CM)), Emu(round(float(ch) * CM)))
    page_w_cm, page_h_cm = base[0] / CM, base[1] / CM
    k = min((page_w_cm - 2 * opts.margin_cm) / rect_w,
            (page_h_cm - 2 * opts.margin_cm) / rect_h)
    ox = (page_w_cm - rect_w * k) / 2.0
    oy = (page_h_cm - rect_h * k) / 2.0
    if opts.left_cm is not None:
        ox = opts.left_cm
    if opts.top_cm is not None:
        oy = opts.top_cm
    return (base[0], base[1], k, ox, oy)


# --------------------------------------------------------------------------
# slide rendering
# --------------------------------------------------------------------------
def render_slide(prs, layout: dict, img_paths: Dict[int, str],
                 k: float, ox: float, oy: float, opts) -> dict:
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
    try:
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(255, 255, 255)
    except Exception:
        pass

    cells = layout["cells"]
    for idx, cell in enumerate(cells):
        l = ox + cell["x"] * k
        t = oy + cell["y"] * k
        w = cell["w"] * k
        h = cell["h"] * k
        pic = slide.shapes.add_picture(
            img_paths[cell["photo_id"]],
            Emu(round(l * CM)), Emu(round(t * CM)),
            Emu(round(w * CM)), Emu(round(h * CM)),
        )
        pic.name = "PHOTO_%02d_%s" % (
            idx + 1, Path(cell.get("name", "img")).stem[:24])
        for side in SIDES:
            v = float((cell.get("crop") or {}).get(side, 0.0))
            if v > 1e-9:
                setattr(pic, "crop_" + side, v)
        _style_picture(pic, opts)

        # Captions live in the TOP-LEFT corner of each photo - the same place
        # as the numbered badge in the F3 preview and in the clipboard EMF.
        cap = _caption_text(opts.caption, idx, cell)
        if cap:
            from caption import caption_width_cm
            ch = min(0.60, max(0.28, h * 0.16))
            fs = max(7.0, min(13.0, w * 1.5))
            # Compact top-left badge, not a bar across the whole photo.
            _textbox(slide, l + 0.08, t + 0.08,
                     caption_width_cm(cap, fs, w), ch, cap, fs,
                     (17, 24, 39), 52000)

        if opts.marks:
            if layout.get("crop_fallback"):
                loss = _crop_loss(cell)
                txt = "CROP -%.1f%%" % loss
                bg, alpha = ((220, 38, 38), 85000) if loss > 10 else \
                            ((217, 119, 6), 85000)
            else:
                d = layout["delta"] * 100.0
                txt = "d%+.1f%%" % d
                a = abs(d)
                bg, alpha = ((220, 38, 38), 85000) if a > 3 else \
                            (((217, 119, 6), 85000) if a > 2 else
                             ((5, 150, 105), 85000))
            # Review marks go to the TOP-RIGHT so they never cover a caption.
            mw = min(2.30, w * 0.72)
            _textbox(slide, max(l + 0.02, l + w - mw - 0.08), t + 0.08,
                     mw, min(0.44, h * 0.18),
                     txt, 8.0, bg, alpha)

    return {"rows": layout["rows"], "cells": len(cells),
            "delta": layout["delta"], "spread": layout["spread"],
            "cropped_count": layout["cropped_count"], "scale": k}


# --------------------------------------------------------------------------
# read-back verification
# --------------------------------------------------------------------------
def verify(path: Path, pages: List[dict], layouts: List[dict],
           page_w: int, page_h: int) -> dict:
    prs = Presentation(str(path))
    if prs.slide_width != page_w or prs.slide_height != page_h:
        raise AssertionError("page size mismatch")
    if len(prs.slides) != len(layouts):
        raise AssertionError("slide count mismatch")

    worst_xywh = 0
    worst_crop = 0.0
    n_pics = 0
    n_cropped = 0
    rect_pics = 0
    non_rect = 0
    for si, slide in enumerate(prs.slides):
        p = pages[si]
        lay = layouts[si]
        k, ox, oy = p["k"], p["ox"], p["oy"]
        pics = [sh for sh in slide.shapes
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
        pics.sort(key=lambda sh: sh.name)
        if len(pics) != len(lay["cells"]):
            raise AssertionError("slide %d picture count %d != %d" % (
                si + 1, len(pics), len(lay["cells"])))
        for pic, cell in zip(pics, lay["cells"]):
            n_pics += 1
            exp = (round((ox + cell["x"] * k) * CM),
                   round((oy + cell["y"] * k) * CM),
                   round(cell["w"] * k * CM),
                   round(cell["h"] * k * CM))
            got = (pic.left, pic.top, pic.width, pic.height)
            worst_xywh = max(worst_xywh,
                             max(abs(a - b) for a, b in zip(exp, got)))
            any_crop = False
            for side in SIDES:
                want = float((cell.get("crop") or {}).get(side, 0.0))
                got_v = float(getattr(pic, "crop_" + side))
                # OOXML stores srcRect in 1/1000 of a percent, so ~1e-5
                # quantisation is expected and is NOT a geometry drift.
                worst_crop = max(worst_crop, abs(want - got_v))
                if got_v > 1e-6:
                    any_crop = True
            if any_crop:
                n_cropped += 1
            geom = pic._element.spPr.find(qn("a:prstGeom"))
            prst = geom.get("prst") if geom is not None else "rect"
            if prst in (None, "rect"):
                rect_pics += 1
            else:
                non_rect += 1
    return {
        "slides": len(prs.slides),
        "pictures": n_pics,
        "independent_pictures": True,
        "page_emu": [prs.slide_width, prs.slide_height],
        "max_box_error_emu": worst_xywh,
        "max_crop_error": round(worst_crop, 8),
        "rect_pictures": rect_pics,
        "non_rect_pictures": non_rect,
        "cropped_pictures": n_cropped,
        "size_mb": round(path.stat().st_size / 1048576, 2),
    }


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="photo_wall F2: export editable pptx")
    p.add_argument("--layout", default="out/layout.json")
    p.add_argument("--out", default=None)
    p.add_argument("--tag", default=None)
    p.add_argument("--candidate", type=int, default=0)
    p.add_argument("--all-pages", action="store_true")
    p.add_argument("--page", choices=["16:9", "4:3"], default=None)
    p.add_argument("--page-fit", choices=["scale", "extend"], default=None)
    p.add_argument("--margin-cm", type=float, default=None)
    p.add_argument("--left-cm", type=float, default=None)
    p.add_argument("--top-cm", type=float, default=None)
    p.add_argument("--max-edge", type=int, default=None,
                   help="working JPEG long edge in px; 0 = keep originals")
    p.add_argument("--quality", type=int, default=None)
    p.add_argument("--caption", choices=["index", "name", "both", "off"],
                   default=None)
    p.add_argument("--marks", action="store_true", default=None)
    p.add_argument("--no-verify", action="store_true")
    return p


def resolve_options(args, cfg_export: dict):
    class O:
        pass
    o = O()
    d = dict(cfg_export or {})
    o.page = args.page or d.get("page", "16:9")
    o.page_fit = args.page_fit or d.get("page_fit", "scale")
    o.margin_cm = args.margin_cm if args.margin_cm is not None else d.get("margin_cm", 0.8)
    # F3e: the window stores page placement / custom page size in the layout
    # snapshot (config.export) so "export PPTX" AND "copy as native group"
    # both see the same style. Explicit CLI switches still win.
    o.left_cm = args.left_cm if args.left_cm is not None else d.get("left_cm")
    o.top_cm = args.top_cm if args.top_cm is not None else d.get("top_cm")
    o.page_w_cm = d.get("page_w_cm")
    o.page_h_cm = d.get("page_h_cm")
    o.max_edge = args.max_edge if args.max_edge is not None else d.get("max_edge_px", 2000)
    o.quality = args.quality if args.quality is not None else d.get("jpeg_quality", 88)
    o.caption = args.caption or d.get("caption", "index")
    o.marks = bool(args.marks) if args.marks is not None else bool(d.get("marks", False))
    o.border_color = d.get("border_color", "E5E7EB")
    o.border_pt = d.get("border_pt", 0.75)
    return o


def main() -> None:
    args = build_parser().parse_args()
    src = Path(args.layout)
    if not src.is_absolute():
        src = ROOT / src
    data = json.loads(src.read_text(encoding="utf-8"))
    cfg = data.get("config", {})
    # Geometry always comes from the layout file (it may have been produced
    # with --auto-height, so its rect differs from the live config). Style
    # defaults come from the live config.json, with a stored snapshot winning.
    live = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
    export_cfg = {**live.get("export", {}), **cfg.get("export", {})}
    opts = resolve_options(args, export_cfg)
    rect = cfg["rect_cm"]
    W, H = rect["w"], rect["h"]

    layouts = (data["candidates"] if args.all_pages
               else [data["candidates"][args.candidate]])
    metas = data["photos"]
    out_dir = ROOT / cfg.get("out_dir", "out")
    out_dir.mkdir(parents=True, exist_ok=True)

    img_paths, img_info = prepare_images(
        metas, out_dir / "_work", opts.max_edge, opts.quality)

    page_w, page_h, k, ox, oy = page_geometry(W, H, opts)
    prs = Presentation()
    prs.slide_width = page_w
    prs.slide_height = page_h

    pages = []
    for lay in layouts:
        info = render_slide(prs, lay, img_paths, k, ox, oy, opts)
        pages.append({"k": k, "ox": ox, "oy": oy, **info})

    suffix = ("_" + args.tag) if args.tag else ""
    dst = Path(args.out) if args.out else out_dir / ("photo_wall%s.pptx" % suffix)
    if not dst.is_absolute():
        dst = ROOT / dst
    dst.parent.mkdir(parents=True, exist_ok=True)

    # PowerPoint/WPS holds an exclusive lock on a deck it has open. Never
    # crash on that: write to an alternate name and say so explicitly.
    original_dst = dst
    try:
        with dst.open("r+b"):
            pass
    except FileNotFoundError:
        # Brand-new output name (e.g. the GUI's first export): nothing is
        # holding the file, so it is safe to write directly.
        pass
    except PermissionError:
        alt = dst.with_name(dst.stem + "_new" + dst.suffix)
        seq = 2
        while True:
            try:
                with alt.open("r+b"):
                    pass
                break
            except FileNotFoundError:
                break
            except PermissionError:
                alt = dst.with_name("%s_new%d%s" % (dst.stem, seq, dst.suffix))
                seq += 1
        dst = alt
    prs.save(str(dst))
    if dst != original_dst:
        print("[F2] NOTE: %s is open in PowerPoint; wrote %s instead. "
              "Close the deck and re-run to refresh the original." % (
                  original_dst.name, dst.name))

    print("[F2] layout=%s  candidate(s)=%d  photos=%d  exif_rotated=%d" % (
        src.name, len(layouts), len(metas), img_info["rotated"]))
    page_label = "custom" if opts.page_fit == "extend" else opts.page
    print("[F2] page=%s %.2fx%.2f cm  fit=%s  scale k=%.5f  origin=(%.2f, %.2f) cm" % (
        page_label, page_w / CM, page_h / CM, opts.page_fit, k, ox, oy))
    print("[F2] working JPEG baked=%d reused=%d max_edge=%d px" % (
        img_info["baked"], img_info["reused"], img_info["max_edge_px"]))
    for i, p in enumerate(pages):
        print("  slide %d: rows=%d cells=%d delta=%+.2f%% spread=%.2f%% cropped=%d" % (
            i + 1, p["rows"], p["cells"], p["delta"] * 100,
            p["spread"] * 100, p["cropped_count"]))

    if not args.no_verify:
        rep = verify(dst, pages, layouts, page_w, page_h)
        print("[F2] verify: pictures=%d slides=%d max_box_err=%d EMU "
              "max_crop_err=%s rect=%d non_rect=%d size=%.2f MB" % (
                  rep["pictures"], rep["slides"], rep["max_box_error_emu"],
                  rep["max_crop_error"], rep["rect_pictures"],
                  rep["non_rect_pictures"], rep["size_mb"]))
        if rep["non_rect_pictures"]:
            raise AssertionError("rounded/clipped shapes still present")
        if rep["max_box_error_emu"] > 1 or rep["max_crop_error"] > 2e-5:
            print("[F2] WARNING: geometry drift, inspect the pptx")
    print("[F2] wrote %s" % dst)


if __name__ == "__main__":
    main()
