"""photo_wall / shared caption text rules.

One definition, three consumers:
    gui_app.PreviewCanvas   -> the on-screen badge (top-left corner)
    export_pptx.render_slide-> a real, editable textbox in the pptx
    clipboard_ppt           -> GDI text in the enhanced metafile / PNG

Keeping it here means "caption off" really removes the label from ALL
outputs, and "caption = name" shows the same wording everywhere.
"""
from __future__ import annotations

from pathlib import Path

MODES = ("index", "name", "both")
LABELS = {
    "index": "序号（01 / 02 …）",
    "name": "文件名",
    "both": "序号 + 文件名",
}


def caption_text(mode: str, idx: int, name: str, limit: int = 22) -> str:
    """Return the label for cell ``idx`` (0-based), or '' when disabled."""
    if mode == "off" or mode not in MODES:
        return ""
    stem = Path(name or "").stem
    if mode == "name":
        return stem[:limit]
    if mode == "both":
        return "%02d  %s" % (idx + 1, stem[:max(4, limit - 4)])
    return "%02d" % (idx + 1)


def caption_width_cm(cap: str, font_pt: float, cell_w_cm: float) -> float:
    """Width of a COMPACT top-left badge, matching the GUI / EMF label.

    The pptx caption used to span the whole photo (``w - 0.16`` cm), which
    rendered as a dark bar across every picture instead of the little square
    badge shown in the tool window. Size it to the text instead.
    """
    if not cap:
        return 0.0
    em = sum(1.0 if ord(ch) > 0x2E80 else 0.62 for ch in cap)
    need = em * font_pt * 0.03528 + 0.24        # pt -> cm + L/R padding
    return min(max(0.72, cell_w_cm - 0.16), max(0.72, need))
