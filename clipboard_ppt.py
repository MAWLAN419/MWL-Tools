"""photo_wall / F3b - one-click "copy to PPT" via the Windows clipboard.

Why an enhanced metafile (EMF)
------------------------------
PowerPoint can only paste what the clipboard offers. A plain bitmap is easy
but freezes the whole wall into one picture. An EMF is different: it is a
list of GDI records, and here EVERY photo is its own EMR_STRETCHDIBITS and
every caption its own EMR_EXTTEXTOUTW. After Ctrl+V, PowerPoint/WPS can do
"Group -> Ungroup" (confirm "Convert to Microsoft Office drawing") and the
wall falls apart into individually selectable pictures. The frame rect is
given in 0.01 mm, so the pasted object is exactly W x H centimetres - no
manual resizing.

A CF_DIB high-resolution bitmap is added in the same clipboard transaction as
a compatibility fallback (Word, WeChat, WPS, ...). A PNG of the same wall is
always written to out/ so there is a manual escape hatch if an EMF ever
misbehaves in a particular Office build.

No COM automation: we never launch/steal the user's running PowerPoint.
Pure ctypes + Pillow.
"""
from __future__ import annotations

import ctypes
import struct
import time
from pathlib import Path
from typing import Dict, Optional

from PIL import Image, ImageDraw, ImageFont

import photo_source
from caption import caption_text

# --------------------------------------------------------------------------
# Win32 bindings (loaded lazily/safely so importing this module never kills
# the GUI on a non-Windows box).
# --------------------------------------------------------------------------
try:
    _gdi = ctypes.WinDLL("gdi32", use_last_error=True)
    _usr = ctypes.WinDLL("user32", use_last_error=True)
    _ker = ctypes.WinDLL("kernel32", use_last_error=True)
    _WIN_OK = True
except Exception as _exc:                                   # pragma: no cover
    _WIN_OK = False
    _WIN_ERR = str(_exc)


class RECT(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                ("right", ctypes.c_long), ("bottom", ctypes.c_long)]


class SIZE(ctypes.Structure):
    _fields_ = [("cx", ctypes.c_long), ("cy", ctypes.c_long)]


class ENHMETAHEADER(ctypes.Structure):
    _fields_ = [("iType", ctypes.c_uint32), ("nSize", ctypes.c_uint32),
                ("rclBounds", RECT), ("rclFrame", RECT),
                ("dSignature", ctypes.c_uint32), ("nVersion", ctypes.c_uint32),
                ("nBytes", ctypes.c_uint32), ("nRecords", ctypes.c_uint32),
                ("nHandles", ctypes.c_uint16), ("sReserved", ctypes.c_uint16),
                ("nDescription", ctypes.c_uint32),
                ("offDescription", ctypes.c_uint32),
                ("nPalEntries", ctypes.c_uint32),
                ("szlDevice", SIZE), ("szlMillimeters", SIZE)]


if _WIN_OK:
    _gdi.CreateEnhMetaFileW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p,
                                        ctypes.POINTER(RECT),
                                        ctypes.c_wchar_p]
    _gdi.CreateEnhMetaFileW.restype = ctypes.c_void_p
    _gdi.CloseEnhMetaFile.argtypes = [ctypes.c_void_p]
    _gdi.CloseEnhMetaFile.restype = ctypes.c_void_p
    _gdi.DeleteEnhMetaFile.argtypes = [ctypes.c_void_p]
    _gdi.DeleteEnhMetaFile.restype = ctypes.c_int
    _gdi.GetEnhMetaFileHeader.argtypes = [ctypes.c_void_p, ctypes.c_uint,
                                          ctypes.c_void_p]
    _gdi.GetEnhMetaFileHeader.restype = ctypes.c_uint
    _gdi.SetMapMode.argtypes = [ctypes.c_void_p, ctypes.c_int]
    _gdi.SetMapMode.restype = ctypes.c_int
    _gdi.SetWindowExtEx.argtypes = [ctypes.c_void_p, ctypes.c_int,
                                    ctypes.c_int, ctypes.c_void_p]
    _gdi.SetWindowExtEx.restype = ctypes.c_int
    _gdi.SetViewportExtEx.argtypes = [ctypes.c_void_p, ctypes.c_int,
                                      ctypes.c_int, ctypes.c_void_p]
    _gdi.SetViewportExtEx.restype = ctypes.c_int
    _gdi.GetDeviceCaps.argtypes = [ctypes.c_void_p, ctypes.c_int]
    _gdi.GetDeviceCaps.restype = ctypes.c_int
    _gdi.StretchDIBits.argtypes = [ctypes.c_void_p] + [ctypes.c_int] * 8 + \
                                 [ctypes.c_void_p, ctypes.c_void_p,
                                  ctypes.c_uint, ctypes.c_uint32]
    _gdi.StretchDIBits.restype = ctypes.c_int
    _gdi.CreateFontW.argtypes = [ctypes.c_int] * 5 + [ctypes.c_uint32] * 8 + \
                                [ctypes.c_wchar_p]
    _gdi.CreateFontW.restype = ctypes.c_void_p
    _gdi.SelectObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    _gdi.SelectObject.restype = ctypes.c_void_p
    _gdi.CreateSolidBrush.argtypes = [ctypes.c_uint32]
    _gdi.CreateSolidBrush.restype = ctypes.c_void_p
    _gdi.DeleteObject.argtypes = [ctypes.c_void_p]
    _gdi.DeleteObject.restype = ctypes.c_int
    _gdi.SetBkMode.argtypes = [ctypes.c_void_p, ctypes.c_int]
    _gdi.SetBkMode.restype = ctypes.c_int
    _gdi.SetTextColor.argtypes = [ctypes.c_void_p, ctypes.c_uint32]
    _gdi.SetTextColor.restype = ctypes.c_uint32
    _gdi.GetTextExtentPoint32W.argtypes = [ctypes.c_void_p,
                                           ctypes.c_wchar_p, ctypes.c_int,
                                           ctypes.POINTER(SIZE)]
    _gdi.GetTextExtentPoint32W.restype = ctypes.c_int
    _gdi.TextOutW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_int,
                              ctypes.c_wchar_p, ctypes.c_int]
    _gdi.TextOutW.restype = ctypes.c_int

    _usr.GetDC.argtypes = [ctypes.c_void_p]
    _usr.GetDC.restype = ctypes.c_void_p
    _usr.ReleaseDC.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    _usr.ReleaseDC.restype = ctypes.c_int
    _usr.FillRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(RECT),
                              ctypes.c_void_p]
    _usr.FillRect.restype = ctypes.c_int
    _usr.OpenClipboard.argtypes = [ctypes.c_void_p]
    _usr.OpenClipboard.restype = ctypes.c_int
    _usr.EmptyClipboard.restype = ctypes.c_int
    _usr.CloseClipboard.restype = ctypes.c_int
    _usr.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    _usr.SetClipboardData.restype = ctypes.c_void_p
    _usr.GetClipboardData.argtypes = [ctypes.c_uint]
    _usr.GetClipboardData.restype = ctypes.c_void_p
    _usr.EnumClipboardFormats.argtypes = [ctypes.c_uint]
    _usr.EnumClipboardFormats.restype = ctypes.c_uint
    _usr.RegisterClipboardFormatW.argtypes = [ctypes.c_wchar_p]
    _usr.RegisterClipboardFormatW.restype = ctypes.c_uint

    _ker.GlobalAlloc.argtypes = [ctypes.c_uint32, ctypes.c_size_t]
    _ker.GlobalAlloc.restype = ctypes.c_void_p
    _ker.GlobalLock.argtypes = [ctypes.c_void_p]
    _ker.GlobalLock.restype = ctypes.c_void_p
    _ker.GlobalUnlock.argtypes = [ctypes.c_void_p]
    _ker.GlobalUnlock.restype = ctypes.c_int
    _ker.GlobalFree.argtypes = [ctypes.c_void_p]
    _ker.GlobalFree.restype = ctypes.c_void_p

CF_ENHMETAFILE = 14
CF_DIB = 8
GMEM_MOVEABLE = 0x0002
DIB_RGB_COLORS = 0
SRCCOPY = 0x00CC0020
MM_TEXT = 1
LOGPIXELSX = 88
LOGPIXELSY = 90
TRANSPARENT = 1
FW_BOLD = 700
DEFAULT_CHARSET = 1
COLOR_DARK = 0x00222222           # COLORREF is 0x00BBGGRR
COLOR_WHITE = 0x00FFFFFF

_FLIP_TOP_BOTTOM = getattr(getattr(Image, "Transpose", Image),
                           "FLIP_TOP_BOTTOM", 1)


# --------------------------------------------------------------------------
# pixels
# --------------------------------------------------------------------------
def _font_px(px_per_cm: float) -> int:
    return max(11, round(px_per_cm * 0.34))


def _pil_font(px_per_cm: float):
    size = _font_px(px_per_cm)
    fonts = Path("C:/Windows/Fonts")
    for name in ("Deng.ttf", "msyh.ttc", "simhei.ttf"):
        p = fonts / name
        if p.exists():
            try:
                return ImageFont.truetype(str(p), size)
            except Exception:
                pass
    return ImageFont.load_default()


def _cell_bitmap(cell, cache: dict, px_per_cm: float,
                 max_edge: int = 1800) -> Image.Image:
    """EXIF-corrected, cropped, then stretched to the cell's exact pixel box."""
    im = photo_source.load_display(cell.path, cache, max_edge=max_edge)
    c = cell.crop or {}
    if max(c.get("left", 0.0), c.get("right", 0.0),
           c.get("top", 0.0), c.get("bottom", 0.0)) > 1e-6:
        iw, ih = im.size
        box = (round(c.get("left", 0.0) * iw),
               round(c.get("top", 0.0) * ih),
               round((1.0 - c.get("right", 0.0)) * iw),
               round((1.0 - c.get("bottom", 0.0)) * ih))
        if box[2] > box[0] and box[3] > box[1]:
            im = im.crop(box)
    w = max(1, round(cell.w * px_per_cm))
    h = max(1, round(cell.h * px_per_cm))
    return im.convert("RGB").resize((w, h), Image.LANCZOS)


def _cell_boxes(lay, px_per_cm: float):
    for c in lay.cells:
        x0 = round(c.x * px_per_cm)
        y0 = round(c.y * px_per_cm)
        x1 = round((c.x + c.w) * px_per_cm)
        y1 = round((c.y + c.h) * px_per_cm)
        yield c, x0, y0, max(1, x1 - x0), max(1, y1 - y0)


def render_wall(lay, W: float, H: float, px_per_cm: float,
                caption_on: bool, caption_mode: str,
                cache: Optional[dict] = None) -> Image.Image:
    """Full-resolution flat preview (also used for CF_DIB / the PNG escape)."""
    cache = cache if cache is not None else {}
    wall = Image.new("RGB", (max(1, round(W * px_per_cm)),
                             max(1, round(H * px_per_cm))), (255, 255, 255))
    for c, x0, y0, cw, ch in _cell_boxes(lay, px_per_cm):
        im = _cell_bitmap(c, cache, px_per_cm)
        if im.size != (cw, ch):
            im = im.resize((cw, ch), Image.LANCZOS)
        wall.paste(im, (x0, y0))
    if caption_on:
        draw = ImageDraw.Draw(wall)
        font = _pil_font(px_per_cm)
        pad = max(3, round(px_per_cm * 0.10))
        for i, (c, x0, y0, _cw, _ch) in enumerate(_cell_boxes(lay, px_per_cm)):
            txt = caption_text(caption_mode, i, c.name)
            if not txt:
                continue
            bb = draw.textbbox((0, 0), txt, font=font)
            tw, th = bb[2] - bb[0], bb[3] - bb[1]
            draw.rectangle([x0 + pad, y0 + pad,
                            x0 + pad + tw + 2 * pad,
                            y0 + pad + th + 2 * pad], fill=(34, 34, 34))
            draw.text((x0 + 2 * pad, y0 + 2 * pad - bb[1]), txt,
                      font=font, fill=(255, 255, 255))
    return wall


def _bgra_bottom_up(im: Image.Image) -> bytes:
    r, g, b = im.convert("RGB").split()
    a = Image.new("L", im.size, 255)
    return Image.merge("RGBA", (b, g, r, a)).transpose(
        _FLIP_TOP_BOTTOM).tobytes()


def _bmi_bytes(w: int, h: int, px_per_cm: float, bits_len: int) -> bytes:
    pels = max(1, round(px_per_cm * 100))       # pixels per metre
    return struct.pack("<IiiHHIIiiII", 40, w, h, 1, 32, 0,
                       bits_len, pels, pels, 0, 0)


def _dib_bytes(im: Image.Image, px_per_cm: float) -> bytes:
    w, h = im.size
    bits = _bgra_bottom_up(im)
    return _bmi_bytes(w, h, px_per_cm, len(bits)) + bits


# --------------------------------------------------------------------------
# enhanced metafile
# --------------------------------------------------------------------------
def _emf_px_per_cm(hdc_ref) -> float:
    """Pixel density the GDI metafile header will actually declare.

    GetDeviceCaps(LOGPIXELSX) can report 96 while the EMF header records
    szlDevice/szlMillimeters of e.g. 2560px/345mm = 188 dpi (DPI
    virtualisation). Office interprets rclBounds with THAT density and
    rclFrame with 0.01 mm, so drawing at 96 dpi makes the pasted wall arrive
    at half size in the top-left corner. Probe an in-memory metafile once and
    use exactly the density GDI writes into the header.
    """
    frame = RECT(0, 0, 1000, 1000)
    probe_dc = _gdi.CreateEnhMetaFileW(hdc_ref, None,
                                       ctypes.byref(frame), None)
    if not probe_dc:
        return 96 / 2.54
    probe = _gdi.CloseEnhMetaFile(probe_dc)
    hdr = ENHMETAHEADER()
    ok = _gdi.GetEnhMetaFileHeader(probe, ctypes.sizeof(hdr),
                                   ctypes.byref(hdr))
    _gdi.DeleteEnhMetaFile(probe)
    if not ok or hdr.szlMillimeters.cx <= 0 or hdr.szlDevice.cx <= 0:
        return 96 / 2.54
    px_per_cm = hdr.szlDevice.cx / hdr.szlMillimeters.cx * 10.0
    return px_per_cm if 20.0 <= px_per_cm <= 400.0 else 96 / 2.54


def render_emf(dst: Path, lay, W: float, H: float, px_per_cm: float,
               caption_on: bool, caption_mode: str,
               cache: Optional[dict] = None):
    """Return a live HENHMETAFILE handle (ownership goes to the clipboard)."""
    if not _WIN_OK:
        raise RuntimeError("Windows GDI unavailable: %s" % _WIN_ERR)
    cache = cache if cache is not None else {}
    hdc_ref = _usr.GetDC(None)
    # rclFrame is in 0.01 mm: 1 cm = 1000 units. This is what makes the
    # pasted object come out at exactly W x H centimetres in PowerPoint.
    frame = RECT(0, 0, round(W * 1000), round(H * 1000))
    emf_path = str(dst.resolve())
    hdc = _gdi.CreateEnhMetaFileW(hdc_ref, emf_path,
                                  ctypes.byref(frame), None)
    if not hdc:
        _usr.ReleaseDC(None, hdc_ref)
        raise OSError("CreateEnhMetaFileW failed (err=%d)" %
                      ctypes.get_last_error())
    hfont = None
    brush = None
    old_font = None
    try:
        # MM_TEXT at the SAME pixel density the metafile header declares (see
        # _emf_px_per_cm). Then rclBounds and rclFrame describe one physical
        # size and Office fills exactly W x H cm on paste. Source bitmaps are
        # rendered 1:1, so GDI never resamples a 32bpp DIB inside the EMF.
        emf_px = _emf_px_per_cm(hdc_ref)
        _gdi.SetMapMode(hdc, MM_TEXT)

        for c, x0, y0, cw, ch in _cell_boxes(lay, emf_px):
            im = _cell_bitmap(c, cache, emf_px)
            iw, ih = im.size
            bits = _bgra_bottom_up(im)
            bmi = ctypes.create_string_buffer(
                _bmi_bytes(iw, ih, emf_px, len(bits)))
            pix = ctypes.create_string_buffer(bits)
            rc = _gdi.StretchDIBits(hdc, x0, y0, iw, ih,
                                    0, 0, iw, ih, pix, bmi,
                                    DIB_RGB_COLORS, SRCCOPY)
            if rc == 0:
                raise OSError("StretchDIBits failed for %s" % c.name)

        if caption_on:
            hfont = _gdi.CreateFontW(_font_px(emf_px), 0, 0, 0, FW_BOLD,
                                     0, 0, 0, DEFAULT_CHARSET, 0, 0, 0, 0,
                                     "Microsoft YaHei")
            old_font = _gdi.SelectObject(hdc, hfont)
            brush = _gdi.CreateSolidBrush(COLOR_DARK)
            _gdi.SetBkMode(hdc, TRANSPARENT)
            _gdi.SetTextColor(hdc, COLOR_WHITE)
            pad = max(2, round(emf_px * 0.10))
            for i, (c, x0, y0, _cw, _ch) in enumerate(
                    _cell_boxes(lay, emf_px)):
                txt = caption_text(caption_mode, i, c.name)
                if not txt:
                    continue
                extent = SIZE()
                _gdi.GetTextExtentPoint32W(hdc, txt, len(txt),
                                           ctypes.byref(extent))
                r = RECT(x0 + pad, y0 + pad,
                         x0 + pad + extent.cx + 2 * pad,
                         y0 + pad + extent.cy + 2 * pad)
                _usr.FillRect(hdc, ctypes.byref(r), brush)
                _gdi.TextOutW(hdc, r.left + pad, r.top + pad, txt, len(txt))
    except Exception:
        # All GDI cleanup must happen while the metafile DC is still alive.
        if old_font:
            _gdi.SelectObject(hdc, old_font)
        if hfont:
            _gdi.DeleteObject(hfont)
        if brush:
            _gdi.DeleteObject(brush)
        bad = _gdi.CloseEnhMetaFile(hdc)
        if bad:
            _gdi.DeleteEnhMetaFile(bad)
        _usr.ReleaseDC(None, hdc_ref)
        raise

    if old_font:
        _gdi.SelectObject(hdc, old_font)
    if hfont:
        _gdi.DeleteObject(hfont)
    if brush:
        _gdi.DeleteObject(brush)
    hemf = _gdi.CloseEnhMetaFile(hdc)
    _usr.ReleaseDC(None, hdc_ref)
    if not hemf:
        raise OSError("CloseEnhMetaFile returned NULL")
    return hemf


# --------------------------------------------------------------------------
# clipboard transaction
# --------------------------------------------------------------------------
def _global_bytes(data: bytes):
    h = _ker.GlobalAlloc(GMEM_MOVEABLE, len(data))
    if not h:
        raise OSError("GlobalAlloc failed")
    ptr = _ker.GlobalLock(h)
    if not ptr:
        _ker.GlobalFree(h)
        raise OSError("GlobalLock failed")
    try:
        ctypes.memmove(ptr, data, len(data))
    finally:
        _ker.GlobalUnlock(h)
    return h


def _open_clipboard(hwnd: int = 0, tries: int = 12) -> None:
    for _ in range(tries):
        # A real Qt HWND is preferred (the window becomes clipboard owner),
        # but offscreen/headless Qt can hand back a pseudo handle. NULL is a
        # perfectly valid owner too, so always fall back to it.
        if hwnd and _usr.OpenClipboard(ctypes.c_void_p(hwnd)):
            return
        if _usr.OpenClipboard(None):
            return
        time.sleep(0.06)                     # Office sometimes holds it briefly
    raise OSError("剪贴板被其它程序占用，请稍后再点一次复制")


def _set_clipboard(hemf, dib: bytes, hwnd: int = 0) -> list:
    _open_clipboard(hwnd)
    placed = []
    try:
        if not _usr.EmptyClipboard():
            raise OSError("EmptyClipboard failed")
        if hemf:
            if _usr.SetClipboardData(CF_ENHMETAFILE, hemf):
                placed.append("EMF 图元（可拆分）")
                hemf = None                  # system owns the handle now
            else:
                raise OSError("SetClipboardData(CF_ENHMETAFILE) failed")
        if dib:
            h = _global_bytes(dib)
            if _usr.SetClipboardData(CF_DIB, h):
                placed.append("DIB 位图（兼容兜底）")
            else:
                _ker.GlobalFree(h)
    finally:
        _usr.CloseClipboard()
        if hemf:
            _gdi.DeleteEnhMetaFile(hemf)     # only if it never made it
    return placed


def inspect_clipboard(hwnd: int = 0) -> dict:
    """Read-only diagnostic: which formats are live, and is the EMF sane?"""
    if not _WIN_OK:
        return {"ok": False, "error": _WIN_ERR}
    _open_clipboard(hwnd)
    try:
        fmts, fmt = [], 0
        for _ in range(64):
            fmt = _usr.EnumClipboardFormats(fmt)
            if not fmt:
                break
            fmts.append(fmt)
        info = {"ok": True, "formats": fmts,
                "has_emf": CF_ENHMETAFILE in fmts,
                "has_dib": CF_DIB in fmts, "emf_header": None}
        if info["has_emf"]:
            h = _usr.GetClipboardData(CF_ENHMETAFILE)
            if h:
                hdr = ENHMETAHEADER()
                if _gdi.GetEnhMetaFileHeader(h, ctypes.sizeof(hdr),
                                             ctypes.byref(hdr)):
                    info["emf_header"] = {
                        "bytes": hdr.nBytes, "records": hdr.nRecords,
                        "frame_0p01mm": [hdr.rclFrame.left, hdr.rclFrame.top,
                                         hdr.rclFrame.right, hdr.rclFrame.bottom],
                        "bounds_px": [hdr.rclBounds.left, hdr.rclBounds.top,
                                      hdr.rclBounds.right, hdr.rclBounds.bottom],
                    }
    finally:
        _usr.CloseClipboard()
    return info


def copy_layout(lay, W: float, H: float, *,
                caption_on: bool = True, caption_mode: str = "index",
                px_per_cm: float = 120.0, out_dir: Optional[Path] = None,
                hwnd: int = 0, cache: Optional[dict] = None,
                include_dib: bool = False) -> Dict:
    """Render the current candidate and put it on the clipboard.

    Returns a dict for the GUI log. Never raises on an EMF problem: the
    bitmap fallback is still a perfectly usable paste.
    """
    if not _WIN_OK:
        raise RuntimeError("此功能需要 Windows 剪贴板：" + _WIN_ERR)
    out_dir = Path(out_dir) if out_dir else Path(__file__).parent / "out"
    out_dir.mkdir(parents=True, exist_ok=True)
    cache = cache if cache is not None else {}

    wall = render_wall(lay, W, H, px_per_cm, caption_on, caption_mode, cache)
    png_path = out_dir / "clipboard_wall.png"
    wall.save(png_path, "PNG",
              dpi=(round(px_per_cm * 2.54), round(px_per_cm * 2.54)))

    emf_path = out_dir / "photo_wall_clip.emf"
    hemf = None
    emf_error = ""
    try:
        hemf = render_emf(emf_path, lay, W, H, px_per_cm,
                          caption_on, caption_mode, cache)
    except Exception as exc:
        emf_error = "%s: %s" % (type(exc).__name__, exc)

    # PowerPoint gives a plain bitmap priority over an EMF when both are
    # offered, which turns the wall into one frozen picture. Offer ONLY the
    # metafile by default (Windows still synthesises CF_BITMAP etc. for other
    # apps). include_dib=True is the compatibility escape hatch.
    dib = _dib_bytes(wall, px_per_cm) if (include_dib or not hemf) else b""
    placed = _set_clipboard(hemf or None, dib, hwnd)

    try:
        report = inspect_clipboard(hwnd)
    except Exception as exc:
        # The clipboard payload is already delivered; diagnostics must never
        # turn a successful copy into a failure.
        report = {"ok": False, "error": str(exc), "formats": [],
                  "has_emf": False, "has_dib": False, "emf_header": None}
    return {
        "placed": placed,
        "emf": str(emf_path) if not emf_error else "",
        "emf_error": emf_error,
        "png": str(png_path),
        "pixels": list(wall.size),
        "px_per_cm": px_per_cm,
        "caption": caption_mode if caption_on else "off",
        "cells": len(lay.cells),
        "inspect": report,
    }
