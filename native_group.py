"""photo_wall / F3c - copy the wall as ONE native, editable PowerPoint group.

Why COM
-------
A metafile (F3b) pastes as a single picture; "Ungroup" on it is a lossy
conversion into Office drawing objects. A native group is different: the
clipboard carries PowerPoint's own "PowerPoint 12.0 Internal Shapes" payload,
so Ctrl+V gives exactly one msoGroup whose children are real <p:pic> pictures
and real textboxes. Ungroup once and every photo can be moved, replaced,
re-cropped, recoloured, and every caption edited as text.

Pipeline
--------
    layout_gui.json --(already-verified F2 exporter)--> temp .pptx
    --(hidden private PowerPoint, DispatchEx)--> Shapes.Range().Group().Copy()

The hidden PowerPoint MUST stay alive as clipboard owner
-------------------------------------------------------
Verified experimentally: if the producing instance quits before the user
presses Ctrl+V, PowerPoint pastes 13 top-level objects (the group PLUS a
duplicate set of 12 loose shapes). Byte-for-byte snapshot/restore of every
clipboard format, OleFlushClipboard, and OleInitialize do NOT fix it - the
consumer PowerPoint needs a live owner process. Keeping one hidden instance
alive gives exactly 1 msoGroup, every time, even across processes.

So this module keeps a module-level session (one app, one presentation) alive
for as long as the tool window is open. shutdown() is called from the GUI's
closeEvent; before quitting it degrades the clipboard to a single clean
bitmap, so a paste attempted after the window closed is still one picture
instead of 13 stray shapes.

DispatchEx creates a PRIVATE instance, so a deck the user already has open is
never touched.
"""
from __future__ import annotations

import contextlib
import ctypes
import io
import itertools
import os
import sys
import threading
import time
from pathlib import Path
from typing import Dict, Optional

ROOT = Path(__file__).resolve().parent
_COUNTER = itertools.count(1)
_LOCK = threading.Lock()

MSO_GROUP = 6
MSO_PICTURE = 13
MSO_TEXTBOX = 17
PP_ALERTS_NONE = 1
PT_PER_CM = 28.3464567

# One hidden PowerPoint per tool-window session. Never Quit until shutdown().
_SESSION: dict = {"app": None, "pres": None, "com": False, "png": None}


class GroupCopyError(RuntimeError):
    """COM unavailable / PowerPoint refused to build the group."""


# --------------------------------------------------------------------------
# clipboard diagnostics
# --------------------------------------------------------------------------
def clipboard_format_names() -> list[str]:
    """Read-only list of the formats currently on the system clipboard."""
    try:
        u = ctypes.windll.user32
    except Exception:
        return []
    # PowerPoint may hold the clipboard lock for a few ms after Copy().
    opened = False
    for _ in range(20):
        if u.OpenClipboard(None):
            opened = True
            break
        time.sleep(0.05)
    if not opened:
        return []
    names = []
    try:
        fmt = 0
        buf = ctypes.create_unicode_buffer(256)
        for _ in range(128):
            fmt = u.EnumClipboardFormats(fmt)
            if not fmt:
                break
            n = u.GetClipboardFormatNameW(fmt, buf, 256)
            names.append(buf.value if n else "CF_%d" % fmt)
    finally:
        u.CloseClipboard()
    return names


def group_on_clipboard() -> bool:
    return any("Internal Shapes" in n for n in clipboard_format_names())


# --------------------------------------------------------------------------
# step 1 - a throwaway pptx, built by the already-verified F2 exporter
# --------------------------------------------------------------------------
def _build_temp_pptx(layout_path: Path, candidate: int, caption: str,
                     out_dir: Path, size_mode: str = "fit") -> Path:
    import export_pptx                       # local: keeps import cheap

    clip_dir = out_dir / "_clip"
    clip_dir.mkdir(parents=True, exist_ok=True)
    with _LOCK:
        n = next(_COUNTER)
    # A unique name avoids PowerPoint reusing an already-open document, which
    # would hand us a slide whose shapes have already been grouped.
    dst = clip_dir / ("_group_%d_%d.pptx" % (os.getpid(), n))
    # size_mode "fit"   -> F2 scales the wall into a 16:9 page with margins,
    #                      which is what the existing export/EMF path shows.
    # size_mode "exact" -> custom page of exactly W x H cm, k=1, zero margin,
    #                      so the pasted group is literally the user's rect.
    size_args = (["--page-fit", "scale", "--page", "16:9"]
                 if size_mode == "fit" else
                 ["--page-fit", "extend", "--margin-cm", "0"])
    old_argv = sys.argv
    try:
        sys.argv = (["export_pptx.py",
                     "--layout", str(layout_path),
                     "--out", str(dst),
                     "--candidate", str(candidate),
                     "--caption", caption] + size_args)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            export_pptx.main()
        log = buf.getvalue().strip()
    finally:
        sys.argv = old_argv
    if not dst.exists():
        # The exporter switches to <name>_new.pptx when the target is locked.
        alt = dst.with_name(dst.stem + "_new" + dst.suffix)
        if alt.exists():
            dst = alt
        else:
            raise GroupCopyError("临时 PPTX 未生成：\n" + log)
    return dst


def _prune_temp_pptx(out_dir: Path, keep: int = 2) -> None:
    """Keep the newest few decks; older ones are never opened again."""
    try:
        files = sorted((out_dir / "_clip").glob("_group_*.pptx"),
                       key=lambda p: p.stat().st_mtime, reverse=True)
        for p in files[keep:]:
            try:
                p.unlink()
            except OSError:
                pass
    except OSError:
        pass


# --------------------------------------------------------------------------
# step 2 - a persistent hidden PowerPoint session
# --------------------------------------------------------------------------
def _ensure_app():
    if _SESSION["app"] is not None:
        return _SESSION["app"]
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    _SESSION["com"] = True
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
    except Exception as exc:
        raise GroupCopyError("无法启动 PowerPoint（可能未安装）：%s" % exc)
    # Both are best-effort: some builds forbid hiding a second instance.
    try:
        app.Visible = False
    except Exception:
        pass
    try:
        app.DisplayAlerts = PP_ALERTS_NONE
    except Exception:
        pass
    _SESSION["app"] = app
    return app


def _drop_dead_app() -> None:
    """Forget a PowerPoint instance whose COM server has disconnected.

    Happens when the user closes all PowerPoint windows (or a test consumer
    calls Quit) and Office tears down the shared process underneath us.
    """
    _SESSION.update({"app": None, "pres": None, "png": None})
    if _SESSION["com"]:
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass
        _SESSION["com"] = False


def _copy_once(pptx: Path, out_dir: Path, size_mode: str,
               caption: str) -> Dict:
    app = _ensure_app()
    old = _SESSION["pres"]
    if old is not None:
        try:
            old.Close()
        except Exception:
            pass
        _SESSION["pres"] = None

    pres = app.Presentations.Open(str(pptx), ReadOnly=True, WithWindow=False)
    _SESSION["pres"] = pres
    slide = pres.Slides(1)
    count = slide.Shapes.Count
    if count == 0:
        raise GroupCopyError("临时幻灯片上没有可复制的照片")

    pictures = sum(1 for i in range(1, count + 1)
                   if slide.Shapes(i).Type == MSO_PICTURE)
    textboxes = sum(1 for i in range(1, count + 1)
                    if slide.Shapes(i).Type == MSO_TEXTBOX)

    if count == 1:
        # Group() needs >= 2 items. One photo is already fully editable.
        target = slide.Shapes(1)
        grouped, children = False, 1
    else:
        target = slide.Shapes.Range().Group()
        grouped, children = True, target.GroupItems.Count

    target.Copy()
    formats = clipboard_format_names()
    if not any("Internal Shapes" in n for n in formats):
        raise GroupCopyError("剪贴板缺少 PowerPoint 原生形状格式；"
                             "可能被其它程序占用")

    # Fallback for a paste attempted AFTER the window has been closed.
    try:
        png = out_dir / "_clip" / "_last_wall.png"
        slide.Export(str(png), "PNG", 1600, 900)
        _SESSION["png"] = png
    except Exception:
        pass

    return {
        "grouped": grouped,
        "children": children,
        "pictures": pictures,
        "textboxes": textboxes,
        "width_pt": float(target.Width),
        "height_pt": float(target.Height),
        "width_cm": float(target.Width) / PT_PER_CM,
        "height_cm": float(target.Height) / PT_PER_CM,
        "formats": formats,
        "size_mode": size_mode,
        "pptx": str(pptx),
        "caption": caption,
    }


def copy_as_group(*, layout_path: Path, candidate: int = 0,
                  caption: str = "index", size_mode: str = "fit",
                  out_dir: Optional[Path] = None) -> Dict:
    """Put the current candidate on the clipboard as ONE editable msoGroup.

    The hidden PowerPoint stays alive. Call shutdown() when the tool closes.
    Raises GroupCopyError when native PowerPoint is unavailable; the GUI then
    falls back to the F3b EMF path.
    """
    try:
        import pythoncom          # noqa: F401  (availability probe)
    except Exception as exc:
        raise GroupCopyError("未安装 pywin32 / PowerPoint COM 不可用：%s" % exc)

    out_dir = Path(out_dir) if out_dir else ROOT / "out"
    out_dir.mkdir(parents=True, exist_ok=True)
    layout_path = Path(layout_path)
    if not layout_path.exists():
        raise GroupCopyError("找不到排版数据：%s" % layout_path)

    pptx = _build_temp_pptx(layout_path, candidate, caption, out_dir,
                            size_mode)
    _prune_temp_pptx(out_dir)

    last = None
    for attempt in range(2):
        try:
            return _copy_once(pptx, out_dir, size_mode, caption)
        except GroupCopyError:
            raise
        except Exception as exc:
            last = exc
            if attempt == 0:
                _drop_dead_app()             # rebuild a fresh hidden instance
                continue
    raise GroupCopyError("%s: %s" % (type(last).__name__, last))


def shutdown() -> bool:
    """Close the hidden PowerPoint and leave a clean single-picture clipboard.

    Only degrades the clipboard if it STILL holds our group - if the user has
    since copied something else, their clipboard is left untouched.
    """
    sess = dict(_SESSION)
    _SESSION.update({"app": None, "pres": None, "com": False, "png": None})
    if sess["app"] is None:
        return False
    degrade = bool(sess["png"]) and group_on_clipboard()
    try:
        if sess["pres"] is not None:
            sess["pres"].Close()
    except Exception:
        pass
    try:
        sess["app"].Quit()
    except Exception:
        pass
    try:
        import pythoncom
        if sess["com"]:
            pythoncom.CoUninitialize()
    except Exception:
        pass
    if degrade and sess["png"].exists():
        try:
            from PIL import Image
            import clipboard_ppt
            with Image.open(sess["png"]) as im:
                dib = clipboard_ppt._dib_bytes(im.convert("RGB"), 120.0)
            clipboard_ppt._set_clipboard(None, dib)
        except Exception:
            pass
    return True
