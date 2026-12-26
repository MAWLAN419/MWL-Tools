"""photo_wall / F3a - desktop window for the whole workflow.

Workflow (matches what the user asked for):
    open window -> click "select photos" -> native file manager -> confirm
    -> photo list appears -> click "start layout" -> preview in the window
    -> (optionally switch candidate) -> click "export PPTX".

Everything below the UI is reused from the already-verified F1/F2 code:
    layout_engine.solve / diagnose   -> geometry
    photo_source.read_meta          -> EXIF-aware aspect ratios
    photo_source.load_display       -> orientation-corrected thumbnails
    export_pptx.main                -> editable pptx (called in-process)

No WebEngine is installed, so the preview is drawn with QPainter. That also
means the window never depends on a browser popping up.
"""
from __future__ import annotations

import base64
import contextlib
import copy
import hashlib
import io
import json
import os
import re
import sys
import traceback
from dataclasses import asdict
from datetime import datetime
from pathlib import Path

def _app_root() -> Path:
    """Frozen exe -> the folder holding the exe; source -> the script folder.

    PyInstaller puts the script inside a temp/_internal folder, so __file__
    would point somewhere read-only.  The portable build keeps config.json,
    presets.json, assets/ and out/ next to the exe instead.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


ROOT = _app_root()

# pythonw has no console; print() would fail if stdout/stderr are None.
def _ensure_streams() -> None:
    for name, filename in (("stdout", "gui_stdout.log"),
                           ("stderr", "gui_stderr.log")):
        if getattr(sys, name, None) is None:
            try:
                setattr(sys, name, open(ROOT / filename, "a", encoding="utf-8"))
            except Exception:
                pass


_ensure_streams()

# Per-user Windows convention: set DPI awareness before any GUI object exists.
try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    pass

from PyQt6.QtCore import (QAbstractNativeEventFilter, QBuffer,  # noqa: E402
                          QByteArray, QIODevice, Qt, QRectF, QTimer, QUrl)
from PyQt6.QtGui import (QColor, QDesktopServices, QFont, QImage,  # noqa: E402
                         QKeySequence, QPainter, QPen, QPixmap, QShortcut)
from PyQt6.QtWidgets import (QAbstractSpinBox, QApplication,  # noqa: E402
                             QCheckBox, QColorDialog, QComboBox, QDialog,
                             QDoubleSpinBox, QFileDialog, QFormLayout, QFrame,
                             QGroupBox, QHBoxLayout, QInputDialog, QLabel,
                             QLineEdit, QListWidget, QListWidgetItem,
                             QMessageBox, QPlainTextEdit, QPushButton,
                             QScrollArea, QSizePolicy, QSpinBox, QVBoxLayout,
                             QWidget)

import photo_source  # noqa: E402
import presets  # noqa: E402
import wps_layout  # noqa: E402

try:                       # 画线模式只对 Windows 有意义；缺了也不影响排版
    import line_mode       # noqa: E402
except Exception:          # pragma: no cover
    line_mode = None
from caption import LABELS, MODES, caption_text  # noqa: E402
from layout_engine import Photo, solve, diagnose  # noqa: E402

IMAGE_FILTER = ("图片文件 (*.jpg *.jpeg *.png *.bmp *.webp *.gif *.tif *.tiff);;"
                "所有文件 (*)")

# The header is narrow, so the copy button carries a short label; the full
# mode description lives in its tooltip and in the header mode badge.
COPY_LABEL_GROUP = "复制到 PPT"
COPY_LABEL_EMF = "复制到 PPT · EMF"

# ---- Blender-style layout tokens: spacing is the primary design rule ----
SPACE = 8          # gap between panels
PAD = 10           # padding inside a panel
GROUP_GAP = 14     # gap between property sheets
ROW_GAP = 5        # gap between rows / controls
FIELD_H = 22       # standard control height
LABEL_W = 76       # fixed property label column
PANEL_W = 306      # left property panel width
TOP_H = 30         # top bar
TOOL_H = 28        # canvas toolbar
STATUS_H = 24      # bottom status strip

# Small PNG arrows for the spin buttons.  The base (Fusion) style draws its
# own arrows in a colour that is invisible on this dark theme, so they are
# supplied as images; missing files simply leave the pad blank.
_ARROW_UP = (ROOT / "assets" / "ui" / "arrow_up.png").as_posix()
_ARROW_DOWN = (ROOT / "assets" / "ui" / "arrow_down.png").as_posix()

# F3e visual language, borrowed from the Grid Forge reference the user sent:
# near-white panels, 1px hairlines, square corners, tiny wide-tracked labels,
# ONE dark primary action, and a calm grey canvas. No gradients / shadows.
BLENDER_QSS = """
/* Blender 2.8+ dark theme, flattened for Qt widgets.
   Spacing is the primary design token here: every row is 20px high with a
   4px gap, property groups are separated by 12px, panels by 6px. */
QWidget { background: transparent; color: #C9C9C9; font-size: 11px; }
QWidget#root { background: #1D1D1D; }

QFrame#topbar { background: #282828; border-bottom: 1px solid #101010; }
QFrame#panel { background: #282828; border: 1px solid #101010; }
QFrame#toolbar { background: #282828; border-bottom: 1px solid #101010; }
QFrame#status { background: #1A1A1A; border-top: 1px solid #101010; }
QFrame#footer { background: #282828; border-top: 1px solid #101010; }

QLabel#logo { background: #ED9E5C; color: #1D1D1D; font-size: 10px;
              font-weight: 700; }
QLabel#brand { color: #E8E8E8; font-size: 12px; font-weight: 600; }
QLabel#eyebrow { color: #7C7C7C; font-size: 9px; }
QLabel#hint { color: #9C9C9C; font-size: 10px; }
QLabel#field { color: #A9A9A9; font-size: 11px; }
QLabel#group { color: #D6D6D6; background: #333333;
               border: 1px solid #232323; padding-left: 6px; font-size: 10px; }
QLabel#badge { color: #C9C9C9; background: #333333; border: 1px solid #1A1A1A;
               border-radius: 2px; padding: 1px 6px; font-size: 10px; }
QLabel#statusText { color: #B4B4B4; font-size: 11px; }

QPushButton { background: #545454; border: 1px solid #363636; border-radius: 3px;
              padding: 2px 7px; color: #E4E4E4; }
QPushButton:hover { background: #656565; }
QPushButton:pressed { background: #464646; }
QPushButton:disabled { background: #3A3A3A; color: #7A7A7A;
                       border-color: #2E2E2E; }
QPushButton:checked { background: #4772B3; border-color: #3A5F96;
                      color: #FFFFFF; }
QPushButton#primary { background: #ED9E5C; border: 1px solid #C9843F;
                      color: #1D1D1D; font-weight: 600; font-size: 12px; }
QPushButton#primary:hover { background: #F7AF72; }
QPushButton#primary:pressed { background: #D98E4C; }
QPushButton#primary:disabled { background: #4A4A4A; color: #8A8A8A;
                               border-color: #3A3A3A; }
QPushButton#ghost { background: transparent; border: 1px solid transparent;
                    color: #9A9A9A; }
QPushButton#ghost:hover { background: #3A3A3A; color: #E0E0E0; }
QPushButton#ghost:checked { background: #4772B3; color: #FFFFFF; }
QPushButton#icon { padding: 0; font-size: 13px; }

QComboBox, QDoubleSpinBox, QSpinBox, QLineEdit, QPlainTextEdit, QListWidget {
    background: #2B2B2B; border: 1px solid #131313; border-radius: 2px;
    color: #E0E0E0; padding: 1px 4px;
    selection-background-color: #4772B3; selection-color: #FFFFFF; }
QComboBox:hover, QDoubleSpinBox:hover, QSpinBox:hover, QLineEdit:hover {
    border-color: #4A4A4A; }
QComboBox:focus, QDoubleSpinBox:focus, QSpinBox:focus, QLineEdit:focus {
    border-color: #4772B3; }
QComboBox::drop-down { width: 15px; border: 0; background: #383838;
                       border-left: 1px solid #232323; }

/* --- numeric fields: value on the LEFT, arrow pad on the RIGHT ----------
   Blender puts the figure at the left edge and a slim up/down pair against
   the right border; the text never collides with the pad because the field
   reserves 20px of right padding. */
QDoubleSpinBox, QSpinBox { padding: 1px 20px 1px 5px; }
QDoubleSpinBox::up-button, QSpinBox::up-button {
    subcontrol-origin: border; subcontrol-position: top right;
    width: 16px; height: 10px; background: #383838;
    border-left: 1px solid #202020; border-top-right-radius: 2px; }
QDoubleSpinBox::down-button, QSpinBox::down-button {
    subcontrol-origin: border; subcontrol-position: bottom right;
    width: 16px; height: 10px; background: #383838;
    border-left: 1px solid #202020; border-bottom-right-radius: 2px; }
QDoubleSpinBox::up-button:hover, QSpinBox::up-button:hover,
QDoubleSpinBox::down-button:hover, QSpinBox::down-button:hover {
    background: #4E4E4E; }
QDoubleSpinBox::up-button:pressed, QSpinBox::up-button:pressed,
QDoubleSpinBox::down-button:pressed, QSpinBox::down-button:pressed {
    background: #4772B3; }
QDoubleSpinBox::up-arrow, QSpinBox::up-arrow {
    image: url(__ARROW_UP__); width: 7px; height: 4px; }
QDoubleSpinBox::down-arrow, QSpinBox::down-arrow {
    image: url(__ARROW_DOWN__); width: 7px; height: 4px; }
QDoubleSpinBox::up-arrow:disabled, QSpinBox::up-arrow:disabled,
QDoubleSpinBox::down-arrow:disabled, QSpinBox::down-arrow:disabled {
    image: none; }
QComboBox QAbstractItemView { background: #2B2B2B; border: 1px solid #131313;
                              selection-background-color: #4772B3;
                              color: #E0E0E0; outline: 0; }

QCheckBox { color: #BEBEBE; spacing: 5px; }
QCheckBox::indicator { width: 12px; height: 12px; border: 1px solid #4A4A4A;
                       background: #2B2B2B; border-radius: 2px; }
QCheckBox::indicator:checked { background: #4772B3; border-color: #5B86C7; }

QListWidget::item { padding: 2px 4px; border-bottom: 1px solid #313131; }
QListWidget::item:hover { background: #333333; }
QListWidget::item:selected { background: #4772B3; color: #FFFFFF; }

QScrollBar:vertical { width: 9px; background: #232323; margin: 0; }
QScrollBar::handle:vertical { background: #4A4A4A; border-radius: 3px;
                              min-height: 26px; }
QScrollBar::handle:vertical:hover { background: #5E5E5E; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar:horizontal { height: 9px; background: #232323; }
QScrollBar::handle:horizontal { background: #4A4A4A; border-radius: 3px;
                                min-width: 26px; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }

QScrollArea { border: 0; background: transparent; }
QToolTip { background: #2B2B2B; color: #DCDCDC; border: 1px solid #545454;
           padding: 3px; }
QMenu { background: #2B2B2B; border: 1px solid #131313; }
QMenu::item { padding: 3px 18px 3px 12px; }
QMenu::item:selected { background: #4772B3; }
QPlainTextEdit { font-family: Consolas, "Courier New", monospace;
                 font-size: 10px; color: #A8A8A8; }
"""

BLENDER_QSS = (BLENDER_QSS.replace("__ARROW_UP__", _ARROW_UP)
                            .replace("__ARROW_DOWN__", _ARROW_DOWN))


def _setup_font(app: QApplication) -> str:
    """Load a real CJK .ttf so Chinese renders on every Qt platform plugin.

    Windows' default UI font is a .ttc collection, which FreeType-based
    plugins (offscreen / minimal) sometimes fail to resolve, producing tofu
    boxes. Registering Deng.ttf explicitly avoids that and is harmless on
    the normal windows platform.
    """
    try:
        from PyQt6.QtGui import QFontDatabase
        fonts = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
        for name in ("Deng.ttf", "simhei.ttf", "msyh.ttc"):
            p = fonts / name
            if not p.exists():
                continue
            fid = QFontDatabase.addApplicationFont(str(p))
            if fid < 0:
                continue
            families = QFontDatabase.applicationFontFamilies(fid)
            if families:
                app.setFont(QFont(families[0], 10))
                return families[0]
    except Exception as exc:
        print("[gui] font setup skipped:", exc)
    return ""


def _fatal(msg: str) -> None:
    try:
        (ROOT / "gui_error.log").write_text(
            datetime.now().isoformat() + "\n" + msg, encoding="utf-8")
    except Exception:
        pass
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, msg[:1200], "Photo Wall - Error", 0x10)
    except Exception:
        pass


class NumField(QDoubleSpinBox):
    """Blender-style numeric field for centimetres / percent values.

    The figure sits at the left edge, the arrow pad at the right border, and
    the wheel edits the value without requiring a click first (Shift+wheel
    is the coarse step, exactly like Blender).
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAlignment(Qt.AlignmentFlag.AlignLeft
                          | Qt.AlignmentFlag.AlignVCenter)

    def wheelEvent(self, event):
        dy = event.angleDelta().y()
        if dy == 0:
            super().wheelEvent(event)
            return
        steps = int(dy / 120) or (1 if dy > 0 else -1)
        if event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
            steps *= 10
        self.setValue(self.value() + steps * self.singleStep())
        event.accept()


class NumInt(QSpinBox):
    """Same left-value / right-pad behaviour for whole numbers."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAlignment(Qt.AlignmentFlag.AlignLeft
                          | Qt.AlignmentFlag.AlignVCenter)

    def wheelEvent(self, event):
        dy = event.angleDelta().y()
        if dy == 0:
            super().wheelEvent(event)
            return
        steps = int(dy / 120) or (1 if dy > 0 else -1)
        if event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
            steps *= 10
        self.setValue(self.value() + steps * self.singleStep())
        event.accept()


class PreviewCanvas(QWidget):
    """Draws the rectangle and every photo at its exact cm coordinates.

    Also the interaction surface for manual editing: click a photo to select
    it, drag it onto another photo to swap the two, drop it on empty space to
    cancel.
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(440, 340)
        self.setAutoFillBackground(True)
        self.setMouseTracking(True)
        self.layout_data = None
        self.rect_w = 24.0
        self.rect_h = 18.0
        self.eps = 0.05
        self.warn_delta = 0.03
        self.caption_on = True
        self.caption_mode = "index"
        self.hint = "请先选照片：选择 / 文件夹 / 拖入 / Ctrl+V 粘贴，再点「开始排版」"
        self.drop_active = False    # a photo drag is hovering the window
        self._src_cache: dict = {}
        self._pm_cache: dict = {}
        # manual editing state
        self.selected = -1          # index into layout_data.cells
        self.editable = False       # True once a layout exists
        self._drag_from = -1        # cell index being dragged
        self._drag_pos = None       # QPointF in widget coords
        self._drag_target = -1      # cell index under the cursor
        self._hover = -1
        self._uniform_crop = False   # every cell cropped the same way
        # callbacks wired up by MainWindow
        self.on_select = None       # callable(int)
        self.on_swap = None         # callable(int, int)
        self.setStyleSheet("background:#242424;")

    # ------------------------------------------------------------ geometry
    def _view(self):
        """(origin_x, origin_y, scale) mapping cm -> widget pixels."""
        pad = 22.0
        scale = min((self.width() - 2 * pad) / max(self.rect_w, 0.01),
                    (self.height() - 2 * pad) / max(self.rect_h, 0.01))
        x0 = (self.width() - self.rect_w * scale) / 2.0
        y0 = (self.height() - self.rect_h * scale) / 2.0
        return x0, y0, scale

    def _cell_rect(self, cell) -> QRectF:
        x0, y0, scale = self._view()
        return QRectF(x0 + cell.x * scale, y0 + cell.y * scale,
                      max(1.0, cell.w * scale), max(1.0, cell.h * scale))

    def _hit(self, px: float, py: float) -> int:
        """Index of the cell under (px, py), or -1."""
        if self.layout_data is None:
            return -1
        for i, c in enumerate(self.layout_data.cells):
            r = self._cell_rect(c)
            if r.contains(px, py):
                return i
        return -1

    # ------------------------------------------------------------- events
    def mousePressEvent(self, event) -> None:
        if not self.editable or self.layout_data is None:
            return
        pos = event.position()
        idx = self._hit(pos.x(), pos.y())
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_from = idx
            self._drag_target = -1
            if idx >= 0:
                self._drag_pos = event.position()
                self.setCursor(Qt.CursorShape.ClosedHandCursor)
        elif event.button() == Qt.MouseButton.RightButton:
            # right click = remove this photo
            if idx >= 0 and self.on_remove:
                self.on_remove(idx)

    def mouseMoveEvent(self, event) -> None:
        if not self.editable or self.layout_data is None:
            return
        pos = event.position()
        if self._drag_from >= 0:
            self._drag_pos = pos
            over = self._hit(pos.x(), pos.y())
            if over != self._drag_from:
                self._drag_target = over
            self.update()
        else:
            h = self._hit(pos.x(), pos.y())
            if h != self._hover:
                self._hover = h
                self.setCursor(Qt.CursorShape.PointingHandCursor if h >= 0
                               else Qt.CursorShape.ArrowCursor)
                self.update()

    def mouseReleaseEvent(self, event) -> None:
        if not self.editable or self.layout_data is None:
            return
        src = self._drag_from
        tgt = self._drag_target
        self._drag_from = -1
        self._drag_target = -1
        self._drag_pos = None
        self.setCursor(Qt.CursorShape.ArrowCursor)
        self.update()
        if event.button() != Qt.MouseButton.LeftButton:
            return
        if src < 0:
            # A click on the empty area clears the selection, the way it does
            # in Blender's viewport. Without this the last orange outline kept
            # glowing until another photo was picked.
            if tgt < 0 and self.selected >= 0:
                self.set_selected(-1)
            return
        if tgt >= 0 and tgt != src and self.on_swap:
            self.on_swap(src, tgt)
        else:
            # a plain click selects
            self.set_selected(src)

    def leaveEvent(self, event) -> None:
        self._hover = -1
        self.update()

    # -------------------------------------------------------------- state
    def set_selected(self, idx: int) -> None:
        if self.selected != idx:
            self.selected = idx
            self.update()
        if self.on_select:
            self.on_select(idx)

    def set_editable(self, on: bool) -> None:
        self.editable = bool(on)
        if not on:
            self.selected = -1
            self._drag_from = -1
            self._drag_target = -1
        self.update()

    def set_caption(self, on: bool, mode: str) -> None:
        """Live preview of the caption switch - no re-layout needed."""
        self.caption_on = bool(on)
        self.caption_mode = mode
        self.update()

    def set_layout(self, lay, rect_w: float, rect_h: float,
                   eps: float, warn_delta: float) -> None:
        self.layout_data = lay
        self.rect_w = rect_w
        self.rect_h = rect_h
        self.eps = eps
        self.warn_delta = warn_delta
        self.hint = ""
        self._pm_cache.clear()
        self.update()

    def clear(self, hint: str) -> None:
        self.layout_data = None
        self.hint = hint
        self.selected = -1
        self._drag_from = -1
        self._drag_target = -1
        self._pm_cache.clear()
        self.update()

    # ------------------------------------------------------ external drops
    def set_drop_active(self, flag: bool) -> None:
        """Toggle the orange drop rim while a photo drag hovers."""
        flag = bool(flag)
        if flag == self.drop_active:
            return
        self.drop_active = flag
        self.update()

    def _draw_drop_overlay(self, p: QPainter) -> None:
        """Orange dashed rim + chip: the same cue Blender uses for a drop zone."""
        if not self.drop_active:
            return
        box = QRectF(self.rect()).adjusted(5.5, 5.5, -5.5, -5.5)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(237, 158, 92, 22))
        p.drawRoundedRect(box, 6, 6)
        pen = QPen(QColor("#ED9E5C"), 2)
        pen.setStyle(Qt.PenStyle.DashLine)
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRoundedRect(box, 6, 6)

        text = "松开鼠标加入照片"
        f = p.font()
        f.setPixelSize(12)
        p.setFont(f)
        tw = p.fontMetrics().horizontalAdvance(text) + 22
        th = 23.0
        tx = (self.width() - tw) / 2.0
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#ED9E5C"))
        p.drawRoundedRect(QRectF(tx, 12.0, tw, th), 4, 4)
        p.setPen(QColor("#1D1D1D"))
        p.drawText(QRectF(tx, 12.0, tw, th),
                   int(Qt.AlignmentFlag.AlignCenter), text)

    def _pixmap(self, cell, w_px: int, h_px: int):
        crop = cell.crop or {}
        key = (cell.path, w_px, h_px,
               round(crop.get("left", 0.0), 4), round(crop.get("right", 0.0), 4),
               round(crop.get("top", 0.0), 4), round(crop.get("bottom", 0.0), 4))
        if key in self._pm_cache:
            return self._pm_cache[key]
        try:
            im = photo_source.load_display(cell.path, self._src_cache,
                                           max_edge=800)
            left = crop.get("left", 0.0)
            right = crop.get("right", 0.0)
            top = crop.get("top", 0.0)
            bottom = crop.get("bottom", 0.0)
            if max(left, right, top, bottom) > 1e-6:
                iw, ih = im.size
                box = (int(round(left * iw)), int(round(top * ih)),
                       int(round((1.0 - right) * iw)),
                       int(round((1.0 - bottom) * ih)))
                if box[2] > box[0] and box[3] > box[1]:
                    im = im.crop(box)
            rgb = im.convert("RGB")
            buf = rgb.tobytes()
            qimg = QImage(buf, rgb.width, rgb.height, rgb.width * 3,
                          QImage.Format.Format_RGB888)
            # IgnoreAspectRatio is intentional: the cell w/h already contain
            # the tiny stretch, and the preview must match the exported pptx.
            pm = QPixmap.fromImage(qimg.copy()).scaled(
                max(1, w_px), max(1, h_px),
                Qt.AspectRatioMode.IgnoreAspectRatio,
                Qt.TransformationMode.SmoothTransformation)
        except Exception:
            pm = QPixmap(max(1, w_px), max(1, h_px))
            pm.fill(QColor("#D8D8D2"))
        self._pm_cache[key] = pm
        return pm

    @staticmethod
    def _badge(p: QPainter, x: float, y: float, text: str,
               bg: QColor, fg: str, max_w: float = 0.0) -> None:
        fm = p.fontMetrics()
        if max_w > 20:
            text = fm.elidedText(text, Qt.TextElideMode.ElideRight,
                                 int(max_w - 12))
        tw = fm.horizontalAdvance(text) + 10
        th = fm.height() + 4
        p.setPen(QPen(Qt.PenStyle.NoPen))
        p.fillRect(QRectF(x, y, tw, th), bg)
        p.setPen(QColor(fg))
        p.drawText(QRectF(x + 5, y + 1, tw - 5, th - 2),
                   int(Qt.AlignmentFlag.AlignVCenter), text)

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.fillRect(self.rect(), QColor("#242424"))

        if self.layout_data is None:
            # Faint paper outline: an empty Blender viewport still shows the
            # scene bounds, and so should this canvas.
            x0, y0, scale = self._view()
            pen = QPen(QColor("#3A3A3A"), 1)
            pen.setStyle(Qt.PenStyle.DashLine)
            p.setPen(pen)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(QRectF(x0, y0, self.rect_w * scale,
                              self.rect_h * scale))
            p.setPen(QColor("#8A8A8A"))
            f = p.font()
            f.setPixelSize(12)
            p.setFont(f)
            p.drawText(self.rect(), int(Qt.AlignmentFlag.AlignCenter), self.hint)
            self._draw_drop_overlay(p)
            p.end()
            return

        x0, y0, scale = self._view()

        # The wall sits on a slightly raised plate, NOT a white sheet of
        # paper: the white glare clashed with the #282828 panel and made every
        # photo look like it was outlined / selected.
        page = QRectF(x0, y0, self.rect_w * scale, self.rect_h * scale)
        p.setPen(QPen(QColor("#434343"), 1))
        p.setBrush(QColor("#2C2C2C"))
        p.drawRect(page)

        lay = self.layout_data
        dragging = self._drag_from >= 0

        # When every cell is cropped, the status strip already reports it
        # ("裁 N 张"); an amber chip on each photo would read as N highlights.
        # Only the exceptions get a per-photo badge.
        losses = []
        for c in lay.cells:
            cr = c.crop or {}
            losses.append(max(cr.get("top", 0.0) + cr.get("bottom", 0.0),
                              cr.get("left", 0.0) + cr.get("right", 0.0)))
        self._uniform_crop = bool(losses) and all(v > 1e-6 for v in losses)

        for i, c in enumerate(lay.cells):
            if dragging and i == self._drag_from:
                continue                      # drawn later, on top of everything
            self._draw_cell(p, lay, i, c, scale)

        # the dragged photo follows the cursor
        if dragging and self._drag_from < len(lay.cells):
            src = lay.cells[self._drag_from]
            r = self._cell_rect(src)
            w, h = r.width(), r.height()
            pos = self._drag_pos
            if pos is not None:
                gx, gy = pos.x() - w / 2.0, pos.y() - h / 2.0
            else:
                gx, gy = r.x(), r.y()
            p.setOpacity(0.85)
            pm = self._pixmap(src, max(1, int(w)), max(1, int(h)))
            p.drawPixmap(QRectF(gx, gy, w, h), pm, QRectF(pm.rect()))
            p.setOpacity(1.0)
            p.setPen(QPen(QColor("#ED9E5C"), 2.0))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(QRectF(gx, gy, w, h))

            # highlight the cell it would land on
            if 0 <= self._drag_target < len(lay.cells):
                tr = self._cell_rect(lay.cells[self._drag_target])
                p.setPen(QPen(QColor("#8FBF7F"), 2.5))
                p.setBrush(QColor(143, 191, 127, 46))
                p.drawRect(tr)
        self._draw_drop_overlay(p)
        p.end()

    def _draw_cell(self, p: QPainter, lay, i: int, c, scale: float) -> None:
        r = self._cell_rect(c)
        pm = self._pixmap(c, max(1, int(round(r.width()))),
                          max(1, int(round(r.height()))))
        p.drawPixmap(r, pm, QRectF(pm.rect()))

        # Hairline separator only: a dark seam, not a bright frame. The old
        # 0.7px #E5E7EB outline read as "selected" on every single photo.
        p.setPen(QPen(QColor(0, 0, 0, 90), 1.0))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(r)

        # TOP-LEFT caption. Switching it off removes the label entirely;
        # the exported pptx and the clipboard EMF follow the same switch.
        if self.caption_on:
            cap = caption_text(self.caption_mode, i, c.name)
            if cap:
                self._badge(p, r.x() + 3, r.y() + 3, cap,
                            QColor(34, 34, 34, 205), "#FFFFFF", r.width() - 6)

        crop = c.crop or {}
        loss = max(crop.get("top", 0.0) + crop.get("bottom", 0.0),
                   crop.get("left", 0.0) + crop.get("right", 0.0))
        if loss > 1e-6 and not self._uniform_crop:
            self._badge(p, r.right() - 62, r.y() + 3,
                        "裁 %.0f%%" % (loss * 100),
                        QColor(84, 60, 30, 205), "#E8C79A")

        # selection / hover outline
        if i == self.selected:
            p.setPen(QPen(QColor("#ED9E5C"), 1.6))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(r.adjusted(-0.8, -0.8, 0.8, 0.8))
        elif i == self._hover and self._drag_from < 0:
            p.setPen(QPen(QColor(255, 255, 255, 80), 1.0))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(r.adjusted(-0.5, -0.5, 0.5, 0.5))

        # Stretch warning: only when this cell actually breaks the tolerance
        # the user set. It used to fire for any delta > 1e-6, which painted
        # an orange frame around every photo of an ordinary layout.
        if abs(c.delta) >= self.eps - 1e-9:
            pen = QPen(QColor("#C4655C"), 1.2)
            pen.setStyle(Qt.PenStyle.DashLine)
            p.setPen(pen)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(r)


# ------------------------------------------------------------ global hotkeys
# WPS keeps a picture selection only while its own window has focus, so the
# in-place layout must be triggerable WITHOUT switching to this window.
# RegisterHotKey + a native event filter does that with no extra dependency.
HOTKEY_LAYOUT = 0xB00B          # Ctrl+Alt+P -> lay the WPS slide out
HOTKEY_UNDO = 0xB00C            # Ctrl+Alt+Z -> put the pictures back
_WM_HOTKEY = 0x0312
_MOD_ALT = 0x0001
_MOD_CONTROL = 0x0002
_MOD_NOREPEAT = 0x4000


class _HotkeyFilter(QAbstractNativeEventFilter):
    """Route RegisterHotKey presses to Python callbacks."""

    def __init__(self, handlers: dict):
        super().__init__()
        self._handlers = handlers

    def nativeEventFilter(self, eventType, message):
        try:
            kind = eventType.data() if hasattr(eventType, "data") else bytes(eventType)
        except Exception:
            return False, 0
        if kind not in (b"windows_generic_MSG", b"windows_dispatcher_MSG"):
            return False, 0
        try:
            from ctypes import wintypes
            msg = wintypes.MSG.from_address(int(message))
            if msg.message == _WM_HOTKEY:
                callback = self._handlers.get(int(msg.wParam))
                if callback is not None:
                    # Never open a dialog from inside a native event filter.
                    QTimer.singleShot(0, callback)
                    return True, 0
        except Exception:
            pass
        return False, 0


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
        # Named parameter presets. The store reader tolerates a missing or
        # broken presets.json, so a first run / hand-edited file is harmless.
        self.preset_store = presets.PresetStore(cfg=self.cfg)
        self._preset_loading = False       # suppress "custom" marking on apply
        self._active_preset = presets.ACTIVE_NONE
        self.paths: list[str] = []
        self._clip_kind = ""
        self._status_pre_drop = ""      # status text to restore after a drag
        self._drag_photos_ok = False
        self.metas = []
        self.photos = []
        self.candidates = []
        self.all_layouts = []
        self.diagnosis = []
        self.rect_w = float(self.cfg["rect_cm"]["w"])
        self.rect_h = float(self.cfg["rect_cm"]["h"])
        self.gap = float(self.cfg["gap_cm"])
        self.eps = float(self.cfg["eps"])
        self.warn_delta = float(self.cfg.get("warn_delta", 0.03))
        self.max_spread = float(self.cfg["max_row_spread"])
        default_caption = str(self.cfg.get("export", {}).get("caption", "index"))
        self.caption_on = default_caption != "off"
        self.caption_mode = default_caption if default_caption in MODES else "index"
        self._clip_cache: dict = {}   # separate from the 800px preview cache
        # manual editing state
        self.selected = -1              # index into the current candidate
        # History snapshots are deep copies of the Layout object, NOT dicts:
        # Layout carries the non-dataclass _original_cells attribute that
        # powers "全部复位" and layout_edit.edited(). asdict() drops it.
        self.undo_stack: list = []     # (label, Layout)
        self.redo_stack: list = []

        self.setWindowTitle("MWL工具")
        self.resize(1460, 960)
        self.setMinimumSize(1180, 760)
        self._build_ui()
        # Photos can also be dropped straight from Explorer, the desktop,
        # WeChat / DingTalk, or WPS. Sub-widgets keep acceptDrops off so the
        # drag always bubbles up to this window.
        self.setAcceptDrops(True)
        # Text fields accept text drops by default and would swallow a photo
        # drag mid-window; switching that off makes every drop reach us.
        for w in self.findChildren(QWidget):
            if isinstance(w, (QLineEdit, QAbstractSpinBox, QPlainTextEdit)):
                w.setAcceptDrops(False)
        self._install_hotkeys()
        self._log("窗口已就绪。第 1 步：选照片——「选择照片…」/「文件夹」/"
                  "「粘贴」(Ctrl+V)，或直接把照片拖进窗口")

    # ------------------------------------------------------------------ UI
    def _build_ui(self) -> None:
        """Blender-style single-column property sheet + big preview.

        Deliberately minimal: photo source, solver parameters, output
        switches, and three pinned actions. Element/tyle/batch panels were
        removed at the user's request, so nothing is hidden behind a tab or
        pushed below the fold.
        """
        self.setObjectName("root")
        self.setStyleSheet(BLENDER_QSS)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ------------------------------------------------------- top bar --
        header = QFrame()
        header.setObjectName("topbar")
        header.setFixedHeight(TOP_H)
        hb = QHBoxLayout(header)
        hb.setContentsMargins(PAD, 0, PAD, 0)
        hb.setSpacing(6)
        logo = QLabel("ML")
        logo.setObjectName("logo")
        logo.setFixedSize(20, 18)
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        brand = QLabel("MWL工具")
        brand.setObjectName("brand")
        sub = QLabel("PHOTO WALL  +  LINE MODE")
        sub.setObjectName("eyebrow")
        hb.addWidget(logo)
        hb.addWidget(brand)
        hb.addWidget(sub)
        hb.addStretch(1)
        # 画线模式：一个开关。点开 = 滚轮上下/Shift 左右/Ctrl 普通缩放 + 4 个边界桩；
        # 再点一下关掉，PowerPoint 恢复原样。
        self.btn_line = QPushButton("画线模式")
        self.btn_line.setObjectName("ghost")
        self.btn_line.setCheckable(True)
        self.btn_line.setFixedHeight(18)
        self.btn_line.setFixedWidth(70)
        self.btn_line.setToolTip(
            "开启后，在 PowerPoint / WPS 演示里画形状时：\n"
            "· 滚轮 = 上下移动视图（原生滚动）\n"
            "· Shift + 滚轮 = 左右移动视图\n"
            "· Ctrl + 滚轮 = 原生粗调放大缩小\n"
            "· 中键 / Alt + 滚轮 = 也是上下移动\n"
            "只在幻灯片窗口是前台时生效，其他软件完全不受影响。\n"
            "再点一下这个按钮就关掉。")
        self.btn_line.toggled.connect(self.on_line_mode_toggled)
        hb.addWidget(self.btn_line)
        self.lbl_mode = QLabel("原生组合")
        self.lbl_mode.setObjectName("badge")
        self.lbl_mode.setToolTip("复制到 PPT 的模式，在左栏「输出」里切换")
        hb.addWidget(self.lbl_mode)
        self.btn_wps = QPushButton("WPS 原地排版")
        self.btn_wps.setObjectName("ghost")
        self.btn_wps.setFixedHeight(18)
        self.btn_wps.setToolTip(
            "把当前 WPS 演示里已有的图片原地排好（Ctrl+Alt+P）\n"
            "· 先把照片插进这一页，想要哪几张就选中哪几张，再按 Ctrl+Alt+P\n"
            "· 什么都没选就排整页；排版范围＝这些图片当前占的最大外框，不用画矩形\n"
            "· 排完仍是原生图片，可以继续拖、改大小、重新裁切\n"
            "· 不满意按 Ctrl+Alt+Z 还原到排版前")
        hb.addWidget(self.btn_wps)
        self.btn_log = QPushButton("日志")
        self.btn_log.setObjectName("ghost")
        self.btn_log.setCheckable(True)
        self.btn_log.setFixedHeight(18)
        self.btn_log.setToolTip("显示 / 隐藏运行日志")
        hb.addWidget(self.btn_log)
        root.addWidget(header)

        body = QHBoxLayout()
        body.setContentsMargins(SPACE, SPACE, SPACE, SPACE)
        body.setSpacing(SPACE)
        root.addLayout(body, 1)

        # ============ left: ONE continuous property sheet (Blender) ======
        panel = QFrame()
        panel.setObjectName("panel")
        panel.setFixedWidth(PANEL_W)
        pv = QVBoxLayout(panel)
        pv.setContentsMargins(0, 0, 0, 0)
        pv.setSpacing(0)

        inner = QWidget()
        col = QVBoxLayout(inner)
        col.setContentsMargins(PAD, PAD, PAD, PAD)
        col.setSpacing(GROUP_GAP)

        # ---- photo source -------------------------------------------------
        sheet, sv = self._sheet("照片源")
        r1 = QHBoxLayout()
        r1.setSpacing(ROW_GAP)
        self.btn_pick = QPushButton("选择照片…")
        self.btn_folder = QPushButton("文件夹")
        self.btn_paste = QPushButton("粘贴")
        self.btn_clear = QPushButton("清空")
        self.btn_pick.setDefault(True)
        self.btn_paste.setToolTip(
            "直接粘贴剪贴板里的照片（Ctrl+V）：\n"
            "· 资源管理器里复制图片文件（或整个文件夹）后粘贴\n"
            "· 截图、网页图片也能直接粘，会存成 out/_paste 下的 PNG\n"
            "已有照片时是追加，重复的自动跳过")
        for b in (self.btn_pick, self.btn_folder, self.btn_paste,
                  self.btn_clear):
            b.setFixedHeight(FIELD_H + 2)
        r1.addWidget(self.btn_pick, 4)
        r1.addWidget(self.btn_folder, 2)
        r1.addWidget(self.btn_paste, 2)
        r1.addWidget(self.btn_clear, 2)
        sv.addLayout(r1)

        self.list = QListWidget()
        # A fixed-height data-block list (Blender style) that must NOT eat the
        # panel's leftover space, but still shrinks to its content so a short
        # photo set leaves no empty hole above the parameters.
        self.list.setFixedHeight(88)
        self.list.setAlternatingRowColors(False)
        self.list.setAcceptDrops(False)   # let photo drops reach the window
        sv.addWidget(self.list)
        self.lbl_count = QLabel("尚未选择照片")
        self.lbl_count.setObjectName("hint")
        sv.addWidget(self.lbl_count)
        col.addWidget(sheet)

        # ---- rectangle / solver -------------------------------------------
        sheet, sv = self._sheet("矩形与参数")
        f2 = QFormLayout()
        f2.setContentsMargins(0, 0, 0, 0)
        f2.setHorizontalSpacing(6)
        f2.setVerticalSpacing(ROW_GAP)
        f2.setLabelAlignment(Qt.AlignmentFlag.AlignRight
                             | Qt.AlignmentFlag.AlignVCenter)

        prow = QHBoxLayout()
        prow.setSpacing(ROW_GAP)
        self.combo_preset = QComboBox()
        self.combo_preset.setFixedHeight(FIELD_H)
        self.combo_preset.setToolTip(
            "切换预设会立即套用全部参数；已有照片时自动重新排版。\n"
            "手动改动任一参数后会显示为「自定义」。")
        self.btn_preset_save = QPushButton("存")
        self.btn_preset_del = QPushButton("删")
        for b in (self.btn_preset_save, self.btn_preset_del):
            b.setFixedSize(24, FIELD_H)
        self.btn_preset_save.setToolTip("把当前参数存成命名预设")
        self.btn_preset_del.setToolTip("删除选中的自定义预设（内置不可删）")
        prow.addWidget(self.combo_preset, 1)
        prow.addWidget(self.btn_preset_save)
        prow.addWidget(self.btn_preset_del)
        f2.addRow(self._lab("预设"), prow)

        self.sp_w = self._dbl(1.0, 60.0, self.rect_w, 2, " cm", 0.1)
        self.sp_h = self._dbl(1.0, 60.0, self.rect_h, 2, " cm", 0.1)
        # 0.25 cm default gap needs a 0.01 step, otherwise a single arrow
        # click jumps a whole centimetre and the wall never looks even.
        self.sp_gap = self._dbl(0.0, 5.0, self.gap, 2, " cm", 0.01)
        self.sp_eps = self._dbl(0.0, 20.0, self.eps * 100, 1, " %", 0.5)
        self.sp_spread = self._dbl(0.0, 100.0, self.max_spread * 100, 1,
                                   " %", 0.5)
        self.sp_maxrow = NumInt()
        self.sp_maxrow.setRange(1, 30)
        self.sp_maxrow.setValue(int(self.cfg["max_per_row"]))
        self.sp_topk = NumInt()
        self.sp_topk.setRange(1, 5)
        self.sp_topk.setValue(int(self.cfg["candidates"]))
        for s in (self.sp_maxrow, self.sp_topk):
            s.setFixedHeight(FIELD_H)
        f2.addRow(self._lab("矩形宽"), self.sp_w)
        f2.addRow(self._lab("矩形高"), self.sp_h)
        f2.addRow(self._lab("统一间距"), self.sp_gap)
        f2.addRow(self._lab("拉伸上限"), self.sp_eps)
        f2.addRow(self._lab("行高差"), self.sp_spread)
        f2.addRow(self._lab("每行最多"), self.sp_maxrow)
        f2.addRow(self._lab("候选数"), self.sp_topk)
        sv.addLayout(f2)

        self.cb_auto = QCheckBox("自动高度（推荐值）")
        self.cb_auto.setToolTip("矩形与照片数量不匹配时，自动改用诊断给出的"
                                "零拉伸推荐高度")
        sv.addWidget(self.cb_auto)
        col.addWidget(sheet)

        # ---- output -------------------------------------------------------
        sheet, sv = self._sheet("输出")
        cr = QHBoxLayout()
        cr.setSpacing(ROW_GAP)
        self.cb_caption = QCheckBox("图片注释")
        self.cb_caption.setChecked(self.caption_on)
        self.cb_caption.setToolTip("每张照片左上角的标签；关闭后预览、"
                                   "复制、导出都不带标签")
        self.combo_cap = QComboBox()
        for m in MODES:
            self.combo_cap.addItem(LABELS[m], m)
        self.combo_cap.setCurrentIndex(MODES.index(self.caption_mode))
        self.combo_cap.setEnabled(self.caption_on)
        self.combo_cap.setFixedHeight(FIELD_H)
        self.combo_cap.setToolTip("注释内容")
        cr.addWidget(self.cb_caption)
        cr.addWidget(self.combo_cap, 1)
        sv.addLayout(cr)

        rr = QHBoxLayout()
        rr.setSpacing(ROW_GAP)
        self.cb_compat = QCheckBox("兼容模式")
        self.cb_compat.setToolTip(
            "默认：PowerPoint 原生组合，粘贴得到 1 个组合，"
            "「取消组合」后每张照片都是独立可编辑图片。\n"
            "WPS 或本机没有 PowerPoint 时勾选，改用 EMF 图元。")
        rr.addWidget(self.cb_compat)
        rr.addStretch(1)
        sv.addLayout(rr)

        sr = QHBoxLayout()
        sr.setSpacing(6)
        sr.addWidget(self._lab("粘贴尺寸"))
        self.combo_size = QComboBox()
        self.combo_size.addItem("铺满", "fit")
        self.combo_size.addItem("精确", "exact")
        self.combo_size.setFixedHeight(FIELD_H)
        self.combo_size.setToolTip(
            "铺满 = 按 16:9 页面等比放大，粘贴即可用。\n"
            "精确 = 严格按你设定的 W × H cm，四周留白。")
        sr.addWidget(self.combo_size, 1)
        sv.addLayout(sr)

        # Canvas gestures have no buttons any more, so state them once here.
        tip = QLabel("拖动＝交换 · 右键＝移除 · Ctrl+Z＝撤销")
        tip.setObjectName("hint")
        tip.setWordWrap(True)
        sv.addWidget(tip)
        col.addWidget(sheet)
        col.addStretch(1)          # slack stays under the last sheet

        scroll = QScrollArea()
        scroll.setWidget(inner)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        pv.addWidget(scroll, 1)

        # ---- pinned action bar (never scrolls, like Blender's operator row)
        foot = QFrame()
        foot.setObjectName("footer")
        fl = QVBoxLayout(foot)
        fl.setContentsMargins(PAD, ROW_GAP + 2, PAD, PAD)
        fl.setSpacing(SPACE - 2)
        self.btn_run = QPushButton("开始排版")
        self.btn_run.setObjectName("primary")
        self.btn_run.setFixedHeight(30)
        self.btn_run.setEnabled(False)
        self.btn_copy = QPushButton(COPY_LABEL_GROUP)
        self.btn_copy.setFixedHeight(26)
        self.btn_copy.setEnabled(False)
        self.btn_export = QPushButton("导出 PPTX")
        self.btn_export.setFixedHeight(FIELD_H + 2)
        self.btn_export.setEnabled(False)
        self.btn_export.setToolTip("生成 16:9 的 PPTX，每张照片都是独立、"
                                   "可逐张编辑的图片")
        self.btn_open = QPushButton("输出文件夹")
        self.btn_open.setFixedHeight(FIELD_H + 2)
        fl.addWidget(self.btn_run)
        fl.addWidget(self.btn_copy)
        ro = QHBoxLayout()
        ro.setSpacing(ROW_GAP)
        ro.addWidget(self.btn_export, 1)
        ro.addWidget(self.btn_open, 1)
        fl.addLayout(ro)
        pv.addWidget(foot)
        body.addWidget(panel, 0)

        # ============ right: canvas + slim toolbar + status ==============
        right = QVBoxLayout()
        right.setSpacing(0)

        bar = QFrame()
        bar.setObjectName("toolbar")
        bar.setFixedHeight(TOOL_H)
        tb = QHBoxLayout(bar)
        tb.setContentsMargins(PAD, 0, PAD, 0)
        tb.setSpacing(6)
        cap = QLabel("预览")
        cap.setObjectName("eyebrow")
        self.lbl_sheet = QLabel("--")
        self.lbl_sheet.setObjectName("hint")
        tb.addWidget(cap)
        tb.addWidget(self.lbl_sheet)
        tb.addStretch(1)
        tb.addWidget(QLabel("方案"))
        self.combo = QComboBox()
        # QComboBox defaults to Expanding; without this it swallows the whole
        # toolbar and the undo/redo pair drifts to the far right.
        self.combo.setSizePolicy(QSizePolicy.Policy.Preferred,
                                 QSizePolicy.Policy.Fixed)
        self.combo.setMinimumWidth(220)
        self.combo.setMaximumWidth(300)
        self.combo.setFixedHeight(FIELD_H)
        self.combo.setPlaceholderText("未排版")
        self.combo.setEnabled(False)
        tb.addWidget(self.combo)
        # Text labels, not arrow glyphs: the bundled DengXian font has no
        # U+21B6 glyph and drew empty boxes on the real UI.
        self.btn_undo = QPushButton("撤销")
        self.btn_redo = QPushButton("重做")
        for b in (self.btn_undo, self.btn_redo):
            b.setFixedHeight(20)
            b.setMinimumWidth(40)
            b.setEnabled(False)
        self.btn_undo.setToolTip("撤销（Ctrl+Z）")
        self.btn_redo.setToolTip("重做（Ctrl+Y）")
        tb.addWidget(self.btn_undo)
        tb.addWidget(self.btn_redo)
        right.addWidget(bar)

        self.canvas = PreviewCanvas()
        right.addWidget(self.canvas, 1)

        status = QFrame()
        status.setObjectName("status")
        status.setFixedHeight(STATUS_H)
        sl = QHBoxLayout(status)
        sl.setContentsMargins(PAD, 0, PAD, 0)
        sl.setSpacing(8)
        self.lbl_status = QLabel("等待排版")
        self.lbl_status.setObjectName("statusText")
        self.lbl_meta = QLabel("就绪")
        self.lbl_meta.setObjectName("hint")
        sl.addWidget(self.lbl_status, 1)
        sl.addWidget(self.lbl_meta)
        right.addWidget(status)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumHeight(96)
        self.log.setVisible(False)
        right.addWidget(self.log)
        body.addLayout(right, 1)

        # ------------------------------------------------------- signals --
        self.btn_log.toggled.connect(self.log.setVisible)
        self.btn_pick.clicked.connect(self.pick_files)
        self.btn_folder.clicked.connect(self.pick_folder)
        self.btn_paste.clicked.connect(self.paste_photos)
        self.btn_clear.clicked.connect(self.clear_photos)
        self.btn_wps.clicked.connect(self.wps_layout_in_slide)
        self.btn_run.clicked.connect(self.run_layout)
        self.btn_copy.clicked.connect(self.copy_to_ppt)
        self.btn_export.clicked.connect(self.export_pptx)
        self.btn_open.clicked.connect(self.open_out)
        self.btn_undo.clicked.connect(self.undo)
        self.btn_redo.clicked.connect(self.redo)
        self.combo.currentIndexChanged.connect(self.on_candidate)
        self.cb_caption.toggled.connect(self.on_caption_change)
        self.combo_cap.currentIndexChanged.connect(self.on_caption_change)
        self.cb_compat.toggled.connect(self.on_compat_change)
        self.canvas.on_select = self.on_cell_selected
        self.canvas.on_swap = self.on_cell_swap
        self.canvas.on_remove = self.on_cell_remove

        for seq, slot in (("Ctrl+Z", self.undo), ("Ctrl+Y", self.redo),
                          ("Ctrl+Shift+Z", self.redo), ("Esc", self.clear_selection)):
            sc = QShortcut(QKeySequence(seq), self)
            sc.activated.connect(slot)

        self.btn_preset_save.clicked.connect(self.save_preset)
        self.btn_preset_del.clicked.connect(self.delete_preset)
        self.combo_preset.currentIndexChanged.connect(self.on_preset_changed)
        for spin in (self.sp_w, self.sp_h, self.sp_gap, self.sp_eps,
                     self.sp_spread, self.sp_maxrow, self.sp_topk):
            spin.valueChanged.connect(self._mark_custom)
        for chk in (self.cb_auto, self.cb_caption, self.cb_compat):
            chk.toggled.connect(self._mark_custom)
        for combo in (self.combo_cap, self.combo_size):
            combo.currentIndexChanged.connect(self._mark_custom)

        self.on_caption_change()          # sync initial values into the canvas
        self._init_presets()              # restore last used preset at startup
        self.log.setVisible(False)
        self.btn_log.setChecked(False)

    # ------------------------------------------------------------- helpers
    @staticmethod
    def _lab(text: str) -> QLabel:
        """Fixed-width right-aligned property label (Blender column rule)."""
        lab = QLabel(text)
        lab.setObjectName("field")
        lab.setFixedWidth(LABEL_W)
        lab.setAlignment(Qt.AlignmentFlag.AlignRight
                         | Qt.AlignmentFlag.AlignVCenter)
        return lab

    @staticmethod
    def _sheet(title: str):
        """One property block: flat title strip + tightly spaced body."""
        box = QWidget()
        v = QVBoxLayout(box)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        head = QLabel("\u25be  " + title)
        head.setObjectName("group")
        head.setFixedHeight(22)
        v.addWidget(head)
        inner = QWidget()
        iv = QVBoxLayout(inner)
        iv.setContentsMargins(0, ROW_GAP + 1, 0, 0)
        iv.setSpacing(ROW_GAP)
        v.addWidget(inner)
        return box, iv

    @staticmethod
    def _dbl(lo, hi, val, dec, suffix, step=None):
        s = NumField()
        s.setRange(lo, hi)
        s.setDecimals(dec)
        s.setValue(val)
        s.setSuffix(suffix)
        s.setFixedHeight(FIELD_H)
        s.setSingleStep(step if step else (10 ** -dec))
        return s

    def _log(self, text: str) -> None:
        self.log.appendPlainText(text)
        print(text)

    # ------------------------------------------------------- named presets
    def _collect_params(self) -> dict:
        """Read every knob from the widgets, in presets.py's canonical units.

        eps / max_spread are fractions here; the spinboxes show percentages.
        """
        return presets.normalize_params({
            "rect_w": self.sp_w.value(),
            "rect_h": self.sp_h.value(),
            "gap": self.sp_gap.value(),
            "eps": self.sp_eps.value() / 100.0,
            "max_spread": self.sp_spread.value() / 100.0,
            "max_per_row": self.sp_maxrow.value(),
            "candidates": self.sp_topk.value(),
            "auto_height": self.cb_auto.isChecked(),
            "caption_on": self.cb_caption.isChecked(),
            "caption_mode": str(self.combo_cap.currentData() or "index"),
            "compat": self.cb_compat.isChecked(),
            "size_mode": str(self.combo_size.currentData() or "fit"),
        })

    def _apply_params(self, p: dict) -> None:
        """Push a preset into the widgets without marking them as custom."""
        p = presets.normalize_params(p)
        self._preset_loading = True
        try:
            self.sp_w.setValue(p["rect_w"])
            self.sp_h.setValue(p["rect_h"])
            self.sp_gap.setValue(p["gap"])
            self.sp_eps.setValue(p["eps"] * 100.0)
            self.sp_spread.setValue(p["max_spread"] * 100.0)
            self.sp_maxrow.setValue(p["max_per_row"])
            self.sp_topk.setValue(p["candidates"])
            self.cb_auto.setChecked(p["auto_height"])
            self.cb_caption.setChecked(p["caption_on"])
            i = self.combo_cap.findData(p["caption_mode"])
            self.combo_cap.setCurrentIndex(i if i >= 0 else 0)
            self.cb_compat.setChecked(p["compat"])
            i = self.combo_size.findData(p["size_mode"])
            self.combo_size.setCurrentIndex(i if i >= 0 else 0)
        finally:
            self._preset_loading = False

    def _sync_state_from_params(self, p: dict) -> None:
        """Keep the internal geometry fields and the preview canvas in sync."""
        self.rect_w = p["rect_w"]
        self.rect_h = p["rect_h"]
        self.gap = p["gap"]
        self.eps = p["eps"]
        self.max_spread = p["max_spread"]
        self.caption_on = p["caption_on"]
        self.caption_mode = p["caption_mode"]
        self.canvas.rect_w = self.rect_w
        self.canvas.rect_h = self.rect_h
        self.canvas.eps = self.eps
        self.canvas.set_caption(self.caption_on, self.caption_mode)

    def _style_export_cfg(self) -> dict:
        """Export appearance, read from config.json.

        The dedicated style panel was removed at the user's request, so page
        size / margin / border / JPEG quality come from config["export"] and
        are written into every layout snapshot. Export, native-group copy and
        batch therefore still agree on one appearance.
        """
        ex = dict(self.cfg.get("export", {}) or {})
        page = str(ex.get("page", "16:9"))
        out = {
            "page": page if page in ("16:9", "4:3") else "16:9",
            "margin_cm": float(ex.get("margin_cm", 0.8)),
            "border_color": str(ex.get("border_color", "E5E7EB")),
            "border_pt": float(ex.get("border_pt", 0.75)),
            "max_edge_px": int(ex.get("max_edge_px", 2000)),
            "jpeg_quality": int(ex.get("jpeg_quality", 88)),
            "marks": bool(ex.get("marks", False)),
            "caption": (self.caption_mode if self.caption_on else "off"),
        }
        # A snapshot may still carry a free-form page / origin from an older
        # layout.json; keep honouring it so old files re-export identically.
        if ex.get("page_w_cm") and ex.get("page_h_cm"):
            out["page_w_cm"] = float(ex["page_w_cm"])
            out["page_h_cm"] = float(ex["page_h_cm"])
        if ex.get("left_cm") is not None or ex.get("top_cm") is not None:
            out["left_cm"] = float(ex.get("left_cm") or 0.0)
            out["top_cm"] = float(ex.get("top_cm") or 0.0)
        return out

    def _refresh_preset_combo(self, select: str) -> None:
        self.combo_preset.blockSignals(True)
        self.combo_preset.clear()
        self.combo_preset.addItem("自定义（未保存）", presets.CUSTOM)
        self.combo_preset.setItemData(0, "当前参数被手动改过，未存成预设",
                                      Qt.ItemDataRole.ToolTipRole)
        for p in self.preset_store.presets:
            label = ("[内置] " if p["builtin"] else "") + p["name"]
            self.combo_preset.addItem(label, p["name"])
            if p.get("note"):
                self.combo_preset.setItemData(
                    self.combo_preset.count() - 1, p["note"],
                    Qt.ItemDataRole.ToolTipRole)
        idx = self.combo_preset.findData(select)
        self.combo_preset.setCurrentIndex(idx if idx >= 0 else 0)
        self.combo_preset.blockSignals(False)
        self._update_preset_buttons()

    def _update_preset_buttons(self) -> None:
        data = self.combo_preset.currentData()
        p = self.preset_store.get(str(data)) if data else None
        self.btn_preset_del.setEnabled(bool(p) and not p["builtin"])

    def _mark_custom(self, *_args) -> None:
        """Any manual knob change means the parameters no longer match a preset."""
        if self._preset_loading:
            return
        if self.combo_preset.currentData() == presets.CUSTOM:
            return
        self.combo_preset.blockSignals(True)
        self.combo_preset.setCurrentIndex(0)
        self.combo_preset.blockSignals(False)
        self._active_preset = presets.ACTIVE_NONE
        self._update_preset_buttons()

    def _init_presets(self) -> None:
        """Restore last session's preset, or leave config.json values alone."""
        p = self.preset_store.active_preset()
        self._refresh_preset_combo(p["name"] if p else presets.CUSTOM)
        if p:
            self._apply_params(p["params"])
            self._sync_state_from_params(p["params"])
            self._active_preset = p["name"]
            self._log("已恢复上次预设「%s」" % p["name"])
        else:
            self._active_preset = presets.ACTIVE_NONE

    @staticmethod
    def _has_manual_edits(candidates) -> bool:
        try:
            import layout_edit
            return any(layout_edit.edited(lay) for lay in candidates)
        except Exception:
            return False

    def on_preset_changed(self, index: int) -> None:
        name = self.combo_preset.itemData(index)
        if not name or name == presets.CUSTOM:
            self._active_preset = presets.ACTIVE_NONE
            self._update_preset_buttons()
            return
        p = self.preset_store.get(str(name))
        if not p:
            return

        if self._has_manual_edits(self.candidates):
            ans = QMessageBox.question(
                self, "切换预设",
                "当前排版含手动微调（拖拽 / 换图 / 移除）。\n"
                "切换预设会重新排版并放弃这些微调，继续吗？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ans != QMessageBox.StandardButton.Yes:
                self.combo_preset.blockSignals(True)
                i = self.combo_preset.findData(
                    self._active_preset or presets.CUSTOM)
                self.combo_preset.setCurrentIndex(i if i >= 0 else 0)
                self.combo_preset.blockSignals(False)
                return

        self._apply_params(p["params"])
        self._sync_state_from_params(p["params"])
        self._active_preset = p["name"]
        self.combo_preset.setToolTip(p.get("note") or "命名参数预设")
        self._update_preset_buttons()
        try:
            self.preset_store.set_active(p["name"])
        except Exception as exc:
            self._log("预设状态写入失败（不影响本次使用）：%s" % exc)
        params = p["params"]
        self._log("已套用预设「%s」：矩形 %.2f × %.2f cm，间距 %.2f cm，"
                  "ε %.1f%%，注释 %s，粘贴 %s" % (
                      p["name"], params["rect_w"], params["rect_h"],
                      params["gap"], params["eps"] * 100,
                      LABELS.get(params["caption_mode"], "关闭")
                      if params["caption_on"] else "关闭",
                      "铺满" if params["size_mode"] == "fit" else "精确"))
        if self.photos and self.candidates:
            self.run_layout()
            self._log("已按新预设重新排版（手动微调已重置）")
        elif self.photos:
            self.lbl_status.setText(
                '<div style="color:#15803D;font-size:13px;line-height:1.6">'
                '预设「%s」已套用，点 <b>「开始排版」</b> 按新参数生成。</div>'
                % p["name"])

    def save_preset(self) -> None:
        cur = str(self.combo_preset.currentData() or "")
        p = self.preset_store.get(cur)
        initial = "" if (not p or p["builtin"]) else cur
        text, ok = QInputDialog.getText(
            self, "保存参数预设",
            "把当前的全部参数存为：\n"
            "输入新名称＝另存；输入同名＝覆盖该预设",
            QLineEdit.EchoMode.Normal, initial)
        if not ok:
            return
        try:
            name = presets.valid_name(text)
        except presets.PresetError as exc:
            QMessageBox.warning(self, "名称无效", str(exc))
            return
        existing = self.preset_store.get(name)
        if existing and existing["builtin"]:
            QMessageBox.warning(self, "不能覆盖",
                                "「%s」是内置预设，请换一个名称。" % name)
            return
        if existing:
            ans = QMessageBox.question(
                self, "覆盖预设", "「%s」已存在，用当前参数覆盖？" % name,
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if ans != QMessageBox.StandardButton.Yes:
                return
        try:
            entry = self.preset_store.put(
                name, self._collect_params(),
                note="保存于 %s" % datetime.now().strftime("%Y-%m-%d %H:%M"))
        except Exception as exc:
            QMessageBox.critical(self, "保存失败", str(exc))
            return
        self._refresh_preset_combo(entry["name"])
        self._active_preset = entry["name"]
        self._log("已保存预设「%s」→ %s" % (
            entry["name"], self.preset_store.path.name))
        self.lbl_status.setText(
            '<div style="color:#15803D;font-size:13px;line-height:1.6">'
            '已保存预设 <b>%s</b>；下次打开窗口会自动恢复这套参数。</div>'
            % entry["name"])

    def delete_preset(self) -> None:
        name = str(self.combo_preset.currentData() or "")
        p = self.preset_store.get(name)
        if not p:
            return
        if p["builtin"]:
            QMessageBox.information(
                self, "内置预设",
                "内置预设不能删除。想改参数，请点「保存」另存为一个新名称。")
            return
        ans = QMessageBox.question(
            self, "删除预设", "确定删除预设「%s」？\n当前参数不会被改动。" % name,
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if ans != QMessageBox.StandardButton.Yes:
            return
        try:
            if not self.preset_store.delete(name):
                return
        except Exception as exc:
            QMessageBox.critical(self, "删除失败", str(exc))
            return
        self._refresh_preset_combo(presets.CUSTOM)
        self._active_preset = presets.ACTIVE_NONE
        self._log("已删除预设「%s」（当前参数保持不变）" % name)

    # ---------------------------------------------------------- photo input
    def _start_dir(self) -> str:
        p = Path(self.cfg.get("source_dir") or "")
        if p.is_dir():
            return str(p)
        return str(Path.home())

    def pick_files(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self, "选择照片（可多选）", self._start_dir(), IMAGE_FILTER)
        if not files:
            self._log("已取消选择")
            return
        self._set_paths(files)

    def pick_folder(self) -> None:
        folder = QFileDialog.getExistingDirectory(
            self, "选择照片所在文件夹", self._start_dir())
        if not folder:
            self._log("已取消选择")
            return
        files = sorted(str(p) for p in Path(folder).iterdir()
                       if p.is_file() and p.suffix.lower() in photo_source.IMAGE_EXT)
        self._set_paths(files)

    # --------------------------------------------------- paste as photo input
    #
    # WPS / Word put SEVERAL flavours on the clipboard when you copy pictures:
    #   * rich text (CF_HTML + RTF) where every picture is its own embedded
    #     object  <- the only flavour that keeps them separate
    #   * one flattened bitmap / EMF of the whole selection
    # Reading the bitmap is exactly what merged N photos into one, so the
    # order below is: real files -> pictures inside rich text -> bitmap.
    RICH_FORMATS = ("text/html", "Rich Text Format", "text/rtf", "text/richtext")

    def photo_paths_from_mime(self, md, image_getter=None) -> list:
        """Photo paths carried by a mime payload — clipboard OR drag & drop.

        The resolution order is what makes WPS / Word multi-selection work:
          1. real files (Explorer, desktop, chat-app temp copies)
          2. pictures embedded in rich text (each picture is its own object)
          3. one bitmap, only as a last resort — that may be N photos flattened
        """
        if md is None:
            self._clip_kind = ""
            return []

        files = (self._clip_file_urls(md)
                 or self._clip_win_filenames(md)
                 or self._clip_plain_paths(md))
        if files:
            self._clip_kind = "files"
            return self._freeze_volatile(files)

        embedded = self._clip_embedded_images(md)
        if embedded:
            self._clip_kind = "rich"
            return embedded

        # WPS sometimes publishes the picture's own bytes under a bare
        # format name ("PNG" / "JPG") instead of mapping it to a bitmap.
        raw = self._clip_raw_image(md)
        if raw:
            self._clip_kind = "raw"
            return [raw]

        img = image_getter() if image_getter is not None else self._mime_image(md)
        if img is not None and not img.isNull():
            saved = self._save_clip_image(img)
            if saved:
                self._clip_kind = "bitmap"
                return [saved]
        self._clip_kind = ""
        return []

    def clipboard_photo_paths(self) -> list:
        """Photo paths sitting on the clipboard, in clipboard order."""
        cb = QApplication.clipboard()
        if cb is None:
            self._clip_kind = ""
            return []
        return self.photo_paths_from_mime(cb.mimeData(), image_getter=cb.image)

    @staticmethod
    def _mime_image(md):
        """The bitmap carried by a drop payload, or a null QImage."""
        try:
            data = md.imageData()
        except Exception:
            return QImage()
        if isinstance(data, QImage):
            return data
        if isinstance(data, QPixmap):
            return data.toImage()
        return QImage()

    def _clip_raw_image(self, md) -> str:
        """Picture bytes published as a bare Windows format, PNG first.

        WPS advertises "PNG" and "JPG" as separate clipboard/drag flavours;
        taking the first one that really is an image beats a resampled bitmap.
        """
        for name in ("PNG", "JPG", "JPEG", "BMP", "GIF", "TIFF"):
            fmt = 'application/x-qt-windows-mime;value="%s"' % name
            if not md.hasFormat(fmt):
                continue
            try:
                data = bytes(md.data(fmt))
            except Exception:
                continue
            ext = self._sniff_ext(data[:16])
            if not ext:
                continue
            saved = self._save_clip_bytes(data, ext)
            if saved:
                return saved
        return ""

    @staticmethod
    def _formats_text(md) -> str:
        if md is None:
            return "（空）"
        return "、".join(md.formats()) or "（空）"

    def _clip_file_urls(self, md) -> list:
        """Explorer / Finder file copy: local file or folder URLs."""
        found: list[str] = []
        if not md.hasUrls():
            return found
        for url in md.urls():
            if not url.isLocalFile():
                continue
            p = Path(url.toLocalFile())
            if p.is_file():
                if self._is_photo_file(p):
                    found.append(str(p))
            elif p.is_dir():
                found.extend(sorted(
                    str(q) for q in p.iterdir()
                    if q.is_file()
                    and q.suffix.lower() in photo_source.IMAGE_EXT))
        return found

    def _is_photo_file(self, p: Path) -> bool:
        """Image by extension, or by magic bytes for extension-less temp copies.

        微信 / 钉钉 sometimes drag out ``%TEMP%\\xxxxxxxx`` with no suffix at
        all, so a name check alone would silently drop them.
        """
        if p.suffix.lower() in photo_source.IMAGE_EXT:
            return True
        try:
            with open(p, "rb") as fh:
                head = fh.read(16)
        except OSError:
            return False
        return bool(self._sniff_ext(head))

    def _clip_win_filenames(self, md) -> list:
        """Bare Windows file-name flavours (some apps skip text/uri-list).

        Qt normally maps CF_HDROP onto text/uri-list, but a handful of
        clients publish only FileNameW / FileName, so read them directly.
        """
        found: list[str] = []
        for fmt, enc in (('application/x-qt-windows-mime;value="FileNameW"',
                          "utf-16-le"),
                         ('application/x-qt-windows-mime;value="FileName"',
                          "mbcs")):
            if not md.hasFormat(fmt):
                continue
            try:
                text = bytes(md.data(fmt)).decode(enc, "ignore")
            except Exception:
                continue
            for part in text.split("\x00"):
                part = part.strip().strip('"')
                if not part:
                    continue
                p = Path(part)
                if p.is_file() and self._is_photo_file(p):
                    found.append(str(p))
                elif p.is_dir():
                    found.extend(sorted(
                        str(q) for q in p.iterdir()
                        if q.is_file()
                        and q.suffix.lower() in photo_source.IMAGE_EXT))
        return found

    def _clip_plain_paths(self, md) -> list:
        """WeChat / DingTalk sometimes drag the picture as a bare path in text."""
        if not md.hasText():
            return []
        found: list[str] = []
        for line in md.text().splitlines():
            line = line.strip().strip('"').strip("'")
            if not line or len(line) > 300:
                continue
            if line.lower().startswith("file://"):
                line = QUrl(line).toLocalFile()
            p = Path(line)
            if p.is_file() and self._is_photo_file(p):
                found.append(str(p))
            elif p.is_dir():
                found.extend(sorted(
                    str(q) for q in p.iterdir()
                    if q.is_file()
                    and q.suffix.lower() in photo_source.IMAGE_EXT))
        return found

    def _freeze_volatile(self, files: list) -> list:
        """Copy chat-app temp files into out/_paste before they vanish.

        WeChat / DingTalk / WPS hand out a file under %TEMP% when you drag a
        picture out; those copies disappear once the chat window refreshes,
        which would break the export later on. The frozen copy is named after
        the content hash, so dragging the same photo twice still de-dupes.
        """
        out: list[str] = []
        cache = ROOT / self.cfg.get("out_dir", "out") / "_paste"
        for f in files:
            src = Path(f)
            if not self._is_volatile(src) or src.parent.resolve() == cache.resolve():
                out.append(str(f))
                continue
            try:
                data = src.read_bytes()
            except OSError:
                out.append(str(f))
                continue
            digest = hashlib.md5(data).hexdigest()[:10]
            ext = src.suffix.lower().lstrip(".")
            if ("." + ext) not in photo_source.IMAGE_EXT:
                ext = self._sniff_ext(data[:16]) or "png"
            cache.mkdir(parents=True, exist_ok=True)
            hits = sorted(cache.glob("drop_%s_*" % digest))
            if hits:
                out.append(str(hits[0]))
                continue
            stem = re.sub(r"[^\w\-]+", "_", src.stem).strip("_")[:24] or "photo"
            target = cache / ("drop_%s_%s.%s" % (digest, stem, ext))
            try:
                target.write_bytes(data)
            except OSError:
                out.append(str(f))
                continue
            out.append(str(target))
        return out

    @staticmethod
    def _is_volatile(path) -> bool:
        """True for %TEMP% copies — the ones a chat app may delete at will."""
        try:
            low = str(Path(path).resolve()).lower()
        except OSError:
            return False
        for var in ("TEMP", "TMP"):
            root = (os.environ.get(var) or "").rstrip("\\/").lower()
            if root and low.startswith(root + os.sep):
                return True
        return "\\temp\\" in low

    def _clip_embedded_images(self, md) -> list:
        """Every picture embedded in the rich-text flavours, one per picture."""
        best: list[str] = []
        seen_sizes: set = set()
        for fmt in self.RICH_FORMATS:
            if not md.hasFormat(fmt):
                continue
            raw = bytes(md.data(fmt))
            # WPS puts the very same 20 MB RTF under "Rich Text Format",
            # "text/rtf" and "text/richtext" — parse each distinct payload once.
            if not raw or len(raw) in seen_sizes:
                continue
            seen_sizes.add(len(raw))
            got = (self._images_from_html(raw) if "html" in fmt
                   else self._images_from_rtf(raw))
            if len(got) > len(best):
                best = got
        seen, out = set(), []
        for path in best:
            key = self._path_key(path)
            if key not in seen:
                seen.add(key)
                out.append(path)
        return out

    def _images_from_html(self, raw: bytes) -> list:
        text = raw.decode("utf-8", "ignore")
        out = []
        for m in re.finditer(
                r"<img\b[^>]*?\bsrc\s*=\s*(?:\"([^\"]+)\"|'([^']+)'|([^\s>]+))",
                text, re.I):
            src = next((g for g in m.groups() if g), "")
            path = self._image_from_src(src)
            if path:
                out.append(path)
        return out

    def _image_from_src(self, src: str) -> str:
        src = (src or "").strip()
        if not src:
            return ""
        low = src.lower()
        if low.startswith("data:"):
            head, _, payload = src.partition(",")
            if "base64" not in head.lower():
                return ""
            try:
                data = base64.b64decode(re.sub(r"\s+", "", payload))
            except Exception:
                return ""
            kind = re.search(r"data:image/([a-z0-9+]+)", head, re.I)
            ext = "png"
            if kind:
                ext = {"jpeg": "jpg", "jpg": "jpg", "png": "png", "gif": "gif",
                       "bmp": "bmp", "webp": "webp",
                       "tiff": "tif"}.get(kind.group(1).lower(), "png")
            return self._save_clip_bytes(data, ext)
        if low.startswith("file:"):
            p = Path(QUrl(src).toLocalFile())
            if p.is_file() and p.suffix.lower() in photo_source.IMAGE_EXT:
                return str(p)
            return ""
        p = Path(src)
        if p.is_file() and p.suffix.lower() in photo_source.IMAGE_EXT:
            return str(p)
        return ""

    def _images_from_rtf(self, raw: bytes) -> list:
        text = raw.decode("latin-1", "ignore")
        out = []
        for group in self._rtf_pict_groups(text):
            data = self._rtf_pict_bytes(group)
            ext = self._sniff_ext(data) if data else ""
            if not ext:
                continue              # EMF / WMF 等矢量图元，跳过
            saved = self._save_clip_bytes(data, ext)
            if saved:
                out.append(saved)
        return out

    @staticmethod
    def _rtf_pict_groups(text: str) -> list:
        """Every brace-balanced ``{\\pict ...}`` group in an RTF stream."""
        groups, i = [], 0
        while True:
            i = text.find("\\pict", i)
            if i < 0:
                return groups
            start = text.rfind("{", 0, i)
            if start < 0:
                return groups
            depth, j = 0, start
            while j < len(text):
                ch = text[j]
                if ch == "\\":
                    j += 2
                    continue
                if ch == "{":
                    depth += 1
                elif ch == "}":
                    depth -= 1
                    if depth == 0:
                        break
                j += 1
            groups.append(text[start:j + 1])
            i = j + 1

    @staticmethod
    def _rtf_pict_bytes(group: str) -> bytes:
        """Hex payload of one picture group -> raw image bytes."""
        body = group.replace("\\\r\n", "").replace("\\\n", "")
        body = re.sub(r"\\bin-?\d+", " ", body)
        body = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", body)   # control words
        body = re.sub(r"[{}]", "", body)
        hex_digits = re.sub(r"[^0-9a-fA-F]", "", body)
        if len(hex_digits) % 2:
            hex_digits = hex_digits[:-1]
        if len(hex_digits) < 16:
            return b""
        try:
            return bytes.fromhex(hex_digits)
        except ValueError:
            return b""

    @staticmethod
    def _sniff_ext(data: bytes) -> str:
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            return "png"
        if data[:3] == b"\xff\xd8\xff":
            return "jpg"
        if data[:6] in (b"GIF87a", b"GIF89a"):
            return "gif"
        if data[:2] == b"BM":
            return "bmp"
        if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
            return "webp"
        return ""

    def _save_clip_bytes(self, data: bytes, ext: str) -> str:
        """Raw image bytes -> a stable file under out/_paste.

        The name is the md5 of the bytes, so pasting the same picture twice
        lands on the same path and the de-dupe collapses it to one photo.
        """
        if not data:
            return ""
        folder = ROOT / self.cfg.get("out_dir", "out") / "_paste"
        folder.mkdir(parents=True, exist_ok=True)
        digest = hashlib.md5(data).hexdigest()[:10]
        target = folder / ("paste_%s.%s" % (digest, ext))
        if not target.exists():
            target.write_bytes(data)
        return str(target)

    def _save_clip_image(self, img) -> str:
        """Bitmap on the clipboard -> PNG under out/_paste."""
        if img is None or img.isNull():
            return ""
        buf = QByteArray()
        sink = QBuffer(buf)
        sink.open(QIODevice.OpenModeFlag.WriteOnly)
        ok = img.save(sink, "PNG")
        sink.close()
        if not ok or buf.isEmpty():
            return ""
        return self._save_clip_bytes(bytes(buf), "png")

    def paste_photos(self) -> None:
        """Ctrl+V / 粘贴按钮：把剪贴板里的照片加进列表。"""
        cb = QApplication.clipboard()
        md = cb.mimeData() if cb is not None else None
        found = self.clipboard_photo_paths()
        if not found:
            self._log("剪贴板里没有图片（格式：%s）：先在资源管理器复制图片文件，"
                      "或截图 / 复制网页图片后再粘贴" % self._formats_text(md))
            self.lbl_status.setText("剪贴板里没有可用的图片")
            return
        self._log("剪贴板格式：%s → 解析出 %d 张" % (
            self._formats_text(md), len(found)))
        if self._clip_kind == "bitmap":
            self._log("注意：剪贴板只提供了一整块合成位图（WPS/Word 常这样），"
                      "所以只能粘成 1 张。想保留每张原图，请在资源管理器里"
                      "选中图片文件后复制，或用「选择照片…」。")
        self._add_paths(found)

    # ---------------------------------------------------- drag & drop input
    #
    # Every Windows app picks its own flavour for a drag payload:
    #   Explorer / 桌面        text/uri-list (real files) + CF_HDROP
    #   微信 / 钉钉            text/uri-list -> a copy under %TEMP%, sometimes
    #                          only text/plain or a raw bitmap
    #   WPS 文字 / 演示        CF_HDROP of a temp render, CF_HTML, or a bitmap
    # All of them go through photo_paths_from_mime(), so the rich-text split
    # that fixes WPS multi-select works here too.

    def _drag_has_photo(self, md) -> bool:
        """Cheap pre-check on drag enter — no payload decoding here.

        Unknown flavours are let through on purpose: some apps hand the real
        data over only at drop time, and refusing early would lose the drag.
        """
        if md is None or not md.formats():
            return False
        if md.hasUrls() or md.hasImage() or md.hasHtml():
            return True
        if any(md.hasFormat(f) for f in self.RICH_FORMATS):
            return True
        if md.hasText():
            low = md.text()[:4000].lower()
            if any(ext in low for ext in (".jpg", ".jpeg", ".png", ".webp")):
                return True
            return False        # a plain text drag, clearly not a photo
        return True             # unknown flavour: decide at drop time

    def _drop_hint(self, on: bool) -> None:
        self.canvas.set_drop_active(on)
        if on:
            self._status_pre_drop = self.lbl_status.text()
            self.lbl_status.setText("松开鼠标，把照片加入列表")
        elif self._status_pre_drop:
            self.lbl_status.setText(self._status_pre_drop)
            self._status_pre_drop = ""

    def dragEnterEvent(self, event) -> None:
        ok = self._drag_has_photo(event.mimeData())
        self._drag_photos_ok = ok
        if ok:
            event.setDropAction(Qt.DropAction.CopyAction)
            event.accept()
            self._drop_hint(True)
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:
        if getattr(self, "_drag_photos_ok", False):
            event.setDropAction(Qt.DropAction.CopyAction)
            event.accept()
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self._drag_photos_ok = False
        self._drop_hint(False)
        event.accept()

    def dropEvent(self, event) -> None:
        self._drag_photos_ok = False
        self._drop_hint(False)
        md = event.mimeData()
        found = self.photo_paths_from_mime(md)
        if not found:
            self._log("拖入的内容没有可用图片（格式：%s）" % self._formats_text(md))
            self.lbl_status.setText("拖入的内容里没有可用的图片")
            self._status_pre_drop = ""
            event.ignore()
            return
        event.setDropAction(Qt.DropAction.CopyAction)
        event.accept()
        self._log("拖入格式：%s → 解析出 %d 张" % (
            self._formats_text(md), len(found)))
        if self._clip_kind == "bitmap":
            self._log("注意：这次拖拽只提供了位图（部分聊天软件会把多张压成一张），"
                      "所以只能得到 1 张。要保留每张原图，请改用资源管理器"
                      "复制原文件，或用「选择照片…」。")
        self._add_paths(found, verb="拖入")

    @staticmethod
    def _path_key(path) -> str:
        """Case-insensitive identity for de-dupe (Windows paths differ by case)."""
        try:
            return str(Path(path).resolve()).lower()
        except OSError:
            return str(path).lower()

    def _add_paths(self, files: list, verb: str = "粘贴") -> None:
        """Append to the current set, skipping photos already in the list."""
        seen = {self._path_key(f) for f in self.paths}
        fresh = []
        for f in files:
            key = self._path_key(f)
            if key in seen:
                continue
            seen.add(key)
            fresh.append(f)
        if not fresh:
            self._log("%s的照片都已经在列表里，跳过 %d 张" % (verb, len(files)))
            self.lbl_status.setText("照片已在列表中，未重复添加")
            return
        self._set_paths(list(self.paths) + fresh, quiet=True)
        self._log("%s新增 %d 张（重复 %d 张已跳过），共 %d 张" % (
            verb, len(fresh), len(files) - len(fresh), len(self.paths)))
        self.lbl_status.setText("%s %d 张，点「开始排版」" % (verb, len(fresh)))

    def keyPressEvent(self, event) -> None:
        """Ctrl+V pastes photos, except where a text field owns the shortcut."""
        if event.matches(QKeySequence.StandardKey.Paste):
            focus = QApplication.focusWidget()
            if not isinstance(focus, (QLineEdit, QAbstractSpinBox)):
                self.paste_photos()
                event.accept()
                return
        super().keyPressEvent(event)

    def _set_paths(self, files: list[str], quiet: bool = False) -> None:
        seen, ordered = set(), []
        for f in files:
            key = self._path_key(f)
            if key not in seen:
                seen.add(key)
                ordered.append(f)
        metas = []
        for f in ordered:
            m = photo_source.read_meta(Path(f), len(metas))
            if m is not None:
                metas.append(m)
        skipped = len(ordered) - len(metas)
        if skipped:
            self._log("有 %d 个文件读不出来（可能已损坏或已被移走），已跳过"
                      % skipped)
        self._set_metas(metas, quiet=quiet)

    def _fit_photo_list(self) -> None:
        """List height = its content, capped: no dead space, no stretched panel."""
        rows = min(max(self.list.count(), 4), 13)
        self.list.setFixedHeight(min(264, 10 + 19 * rows))

    def _set_metas(self, metas, info: dict = None, photos=None,
                   quiet: bool = False) -> None:
        """Install an already-read photo set: file dialog OR random sample."""
        self.metas = list(metas)
        self.paths = [m.path for m in self.metas]
        if photos is None:
            photos = [Photo(id=m.id, name=m.name, path=m.path,
                            ratio=m.ratio, w_px=m.disp_w, h_px=m.disp_h)
                      for m in self.metas]
        self.photos = list(photos)
        self.list.clear()
        for m in self.metas:
            tag = "EXIF 转正" if m.rotated else ("横" if m.ratio >= 1 else "竖")
            short = m.name if len(m.name) <= 20 else m.name[:17] + "…"
            item = QListWidgetItem("%02d  %s  %.3f %s" % (
                m.id + 1, short, m.ratio, tag))
            item.setToolTip(m.name)
            self.list.addItem(item)
        self._fit_photo_list()
        rot = sum(1 for m in self.metas if m.rotated)
        self.lbl_count.setText("已选 %d 张（EXIF 转正 %d 张）" %
                               (len(self.metas), rot))
        if not quiet:
            self._log("已选 %d 张照片，其中 %d 张需 EXIF 转正%s" % (
                len(self.metas), rot,
                ("，seed=%s" % info["seed"]) if info and info.get("seed") else ""))
        self.btn_run.setEnabled(bool(self.photos))
        self.btn_export.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.combo.setEnabled(False)
        self.combo.clear()
        self.canvas.clear("照片已就位，点「开始排版」查看效果")
        self.lbl_status.setText("照片已就位，点「开始排版」查看效果")
        self.lbl_sheet.setText("%d 张 · 待排版" % len(self.metas))

    # ----------------------------------------------- F3e sampling / batch
    def clear_photos(self) -> None:
        self.paths, self.metas, self.photos = [], [], []
        self.candidates, self.all_layouts, self.diagnosis = [], [], []
        self.list.clear()
        self._fit_photo_list()
        self.lbl_sheet.setText("SHEET 01")
        self.undo_stack, self.redo_stack = [], []
        self._refresh_history_buttons()
        self.lbl_count.setText("尚未选择照片")
        self.btn_run.setEnabled(False)
        self.btn_export.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.combo.clear()
        self.combo.setEnabled(False)
        self.canvas.clear("请先选照片：选择 / 文件夹 / 拖入 / Ctrl+V 粘贴，再点「开始排版」")
        self.lbl_status.setText("等待排版")
        self._log("已清空照片列表")

    # -------------------------------------------------------------- layout
    def run_layout(self) -> None:
        if not self.photos:
            QMessageBox.warning(self, "提示", "请先选择照片")
            return
        self.rect_w = self.sp_w.value()
        self.rect_h = self.sp_h.value()
        self.gap = self.sp_gap.value()
        self.eps = self.sp_eps.value() / 100.0
        self.max_spread = self.sp_spread.value() / 100.0
        top_k = self.sp_topk.value()
        max_per_row = self.sp_maxrow.value()

        def solve_at(h):
            return solve(self.photos, self.rect_w, h, self.gap,
                         eps=self.eps, max_spread=self.max_spread,
                         max_per_row=max_per_row, top_k=top_k)

        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        self.lbl_status.setText("正在计算排版…")
        QApplication.processEvents()
        try:
            self.candidates, self.all_layouts = solve_at(self.rect_h)
            self.diagnosis = diagnose(self.all_layouts, self.rect_h, self.gap)
            if self.cb_auto.isChecked() and self.diagnosis:
                h_new = self.diagnosis[0]["H_suggest_cm"]
                if abs(h_new - self.rect_h) > 0.005:
                    self.rect_h = h_new
                    self.sp_h.setValue(h_new)
                    self.candidates, self.all_layouts = solve_at(h_new)
                    self.diagnosis = diagnose(self.all_layouts, h_new, self.gap)
                    self._log("自动高度：%.2f cm（%d 行）" %
                              (h_new, self.diagnosis[0]["rows"] if self.diagnosis else 0))
        except Exception as exc:
            QApplication.restoreOverrideCursor()
            self._log("排版失败：%s" % exc)
            QMessageBox.critical(self, "排版失败", str(exc))
            return
        QApplication.restoreOverrideCursor()

        self.combo.blockSignals(True)
        self.combo.clear()
        for i, lay in enumerate(self.candidates):
            self.combo.addItem("%s · %d 行 · δ %+.2f%% · 行高差 %.1f%% · 裁 %d 张" % (
                chr(65 + i), lay.rows, lay.delta * 100,
                lay.spread * 100, lay.cropped_count))
        self.combo.blockSignals(False)
        # clear() leaves currentIndex at -1 on some Qt/platform combinations;
        # on_candidate() would then return early and the canvas would stay
        # empty. Pin it to the first candidate explicitly.
        self.combo.setCurrentIndex(0 if self.candidates else -1)
        self.combo.setEnabled(bool(self.candidates))
        self.btn_export.setEnabled(bool(self.candidates))
        self.btn_copy.setEnabled(bool(self.candidates))
        self._log("排版完成：%d 个候选，矩形 %.2f × %.2f cm，间距 %.2f cm" % (
            len(self.candidates), self.rect_w, self.rect_h, self.gap))
        if self.diagnosis:
            self._log("零拉伸推荐高度：%s" % " / ".join(
                "%d 行 → %.2f cm" % (d["rows"], d["H_suggest_cm"])
                for d in self.diagnosis))
        self.on_candidate(self.combo.currentIndex()
                          if self.combo.currentIndex() >= 0 else 0)

    def on_candidate(self, index: int) -> None:
        if index < 0 or index >= len(self.candidates):
            return
        lay = self.candidates[index]
        self.canvas.set_layout(lay, self.rect_w, self.rect_h,
                               self.eps, self.warn_delta)
        self.canvas.set_editable(True)
        self.selected = -1
        # A fresh solve must not inherit the previous orange outline: the
        # canvas only clears it through set_selected(), which a re-layout
        # never calls.
        self.canvas.selected = -1
        self.canvas.update()
        self.undo_stack, self.redo_stack = [], []
        self._refresh_history_buttons()
        self._refresh_edit_panel()
        self._update_status()

    def _update_status(self) -> None:
        """Status line for the CURRENT candidate (solver or edited)."""
        idx = max(0, self.combo.currentIndex())
        if idx >= len(self.candidates):
            return
        lay = self.candidates[idx]
        clean = (not lay.crop_fallback) and lay.spread <= self.max_spread
        colour = "#8FBF7F" if clean else ("#E0A458" if not lay.crop_fallback
                                          else "#D97A7A")
        tip = ""
        if lay.crop_fallback and self.diagnosis:
            tip = ("　建议：把矩形高度改为 <b>%.2f cm</b> 可零裁切" %
                   self.diagnosis[0]["H_suggest_cm"])
        edited = ""
        try:
            import layout_edit
            if layout_edit.edited(lay):
                edited = "　<b>已手动微调</b>"
        except Exception:
            pass
        # After a manual edit the per-cell delta is the honest number; when
        # the distortion was converted to a crop, say so instead of showing
        # a misleading "0.00% stretch".
        stretch = "拉伸 <b>%+.2f%%</b>" % (lay.delta * 100)
        if lay.crop_fallback:
            stretch = "裁切 <b>%d 张</b>" % lay.cropped_count
        self.lbl_sheet.setText("%d 张 · %d 行" % (len(lay.cells), lay.rows))
        # One line inside a 24px Blender-style status strip.
        self.lbl_status.setText(
            '<span style="color:%s;font-weight:600">方案 %s</span>'
            '<span style="color:#B4B4B4">　%d 行　%s　行高差 %.2f%%'
            '　贴齐 %.4f cm%s%s</span>' % (
                colour, chr(65 + idx), lay.rows, stretch,
                lay.spread * 100,
                max(abs(lay.check_w - self.rect_w),
                    abs(lay.check_h - self.rect_h)), edited, tip))

    # ------------------------------------------------- manual editing
    def _current_layout(self):
        idx = max(0, self.combo.currentIndex())
        if idx >= len(self.candidates):
            return None
        return self.candidates[idx]

    def _snapshot(self):
        """(Layout, selected index) - a deep copy keeps _original_cells."""
        lay = self._current_layout()
        if lay is None:
            return None
        return (copy.deepcopy(lay), self.selected)

    def _push_undo(self, label: str) -> None:
        snap = self._snapshot()
        if snap is None:
            return
        self.undo_stack.append((label, snap))
        if len(self.undo_stack) > 40:
            self.undo_stack.pop(0)
        self.redo_stack.clear()        # a new edit invalidates the redo chain
        self._refresh_history_buttons()

    def _install_snapshot(self, snap, message: str) -> None:
        idx = max(0, self.combo.currentIndex())
        if snap is None or idx >= len(self.candidates):
            return
        lay = copy.deepcopy(snap[0])
        self.candidates[idx] = lay
        self.selected = snap[1] if 0 <= snap[1] < len(lay.cells) else -1
        self.canvas.set_layout(lay, self.rect_w, self.rect_h,
                               self.eps, self.warn_delta)
        self.canvas.set_selected(self.selected)
        self._refresh_edit_panel()
        self._update_status()
        self._refresh_combo_label(idx)
        self._refresh_history_buttons()
        self._log(message)

    def undo(self) -> None:
        if not self.undo_stack:
            return
        label, before = self.undo_stack.pop()
        current = self._snapshot()
        if current is None:
            return
        self.redo_stack.append((label, current))
        self._install_snapshot(before, "已撤销：%s" % label)

    def redo(self) -> None:
        if not self.redo_stack:
            return
        label, after = self.redo_stack.pop()
        current = self._snapshot()
        if current is None:
            return
        self.undo_stack.append((label, current))
        self._install_snapshot(after, "已重做：%s" % label)

    def clear_selection(self) -> None:
        """Drop the orange outline (Esc, or a click on the empty canvas)."""
        if self.selected < 0 and self.canvas.selected < 0:
            return
        self.canvas.set_selected(-1)

    def _refresh_history_buttons(self) -> None:
        self.btn_undo.setEnabled(bool(self.undo_stack))
        self.btn_redo.setEnabled(bool(self.redo_stack))
        u = ("撤销：%s" % self.undo_stack[-1][0]) if self.undo_stack else "没有可撤销的操作"
        r = ("重做：%s" % self.redo_stack[-1][0]) if self.redo_stack else "没有可重做的操作"
        self.btn_undo.setToolTip(u + "（Ctrl+Z）")
        self.btn_redo.setToolTip(r + "（Ctrl+Y）")

    def _apply_edit(self, new_lay, label: str) -> None:
        """Install an edited layout and refresh everything downstream."""
        import layout_edit
        idx = max(0, self.combo.currentIndex())
        if idx >= len(self.candidates):
            return
        # keep the solver's original cells so "全部复位" always works
        if not getattr(new_lay, "_original_cells", None):
            new_lay._original_cells = copy.deepcopy(
                self.candidates[idx].cells)
        self.candidates[idx] = new_lay
        self.canvas.set_layout(new_lay, self.rect_w, self.rect_h,
                               self.eps, self.warn_delta)
        self.canvas.set_selected(min(self.selected, len(new_lay.cells) - 1)
                                 if new_lay.cells else -1)
        self._refresh_edit_panel()
        self._update_status()
        # the combo shows the solver's numbers; refresh it in place
        self._refresh_combo_label(idx)
        self._log("%s：裁切 %d 张，最大拉伸 %+.2f%%，贴齐误差 %.4f cm" % (
            label, new_lay.cropped_count, new_lay.delta * 100,
            max(abs(new_lay.check_w - self.rect_w),
                abs(new_lay.check_h - self.rect_h))))
        self._refresh_history_buttons()

    def _refresh_combo_label(self, idx: int) -> None:
        lay = self.candidates[idx]
        self.combo.blockSignals(True)
        self.combo.setItemText(idx, "%s　%d 行　δ %+.1f%%　裁 %d" % (
            chr(65 + idx), lay.rows, lay.delta * 100,
            lay.cropped_count))
        self.combo.blockSignals(False)

    def _refresh_edit_panel(self) -> None:
        """Keep the status strip in sync after a selection or manual edit.

        The element list / per-element buttons were removed with the other
        panels, so the canvas and shortcuts are now the only editing surface.
        """
        lay = self._current_layout()
        has = lay is not None and bool(lay.cells)
        sel = self.selected
        if not has:
            self.lbl_meta.setText("就绪")
            self._refresh_history_buttons()
            return
        if 0 <= sel < len(lay.cells):
            c = lay.cells[sel]
            crop = c.crop or {}
            loss = max(crop.get("top", 0.0) + crop.get("bottom", 0.0),
                       crop.get("left", 0.0) + crop.get("right", 0.0))
            self.lbl_meta.setText(
                "已选 #%02d · 显示比例 %.3f%s" % (
                    sel + 1, c.shown_ratio,
                    (" · 裁 %.0f%%" % (loss * 100)) if loss > 1e-6 else ""))
        else:
            self.lbl_meta.setText("就绪")
        self._refresh_history_buttons()

    def on_cell_selected(self, idx: int) -> None:
        self.selected = idx
        # Set the canvas field directly: PreviewCanvas.set_selected() calls
        # its on_select callback, which is this method -> recursion. The
        # LAYER STACK and the canvas must stay in sync without that loop.
        if self.canvas.selected != idx:
            self.canvas.selected = idx
            self.canvas.update()
        self._refresh_edit_panel()

    def on_cell_swap(self, i: int, j: int) -> None:
        import layout_edit
        lay = self._current_layout()
        if lay is None:
            return
        try:
            self._push_undo("交换")
            new = layout_edit.swap_cells(lay, i, j, self.rect_w, self.gap,
                                          self.eps)
        except Exception as exc:
            self.undo_stack.pop()
            self._log("交换失败：%s" % exc)
            return
        self.selected = j
        self._apply_edit(new, "已交换 #%02d ↔ #%02d" % (i + 1, j + 1))

    def on_cell_remove(self, idx: int) -> None:
        self.remove_photo(idx)

    def remove_photo(self, idx: int = None) -> None:
        import layout_edit
        lay = self._current_layout()
        if lay is None:
            return
        if idx is None:
            idx = self.selected
        if not (0 <= idx < len(lay.cells)):
            return
        try:
            self._push_undo("移除")
            new = layout_edit.remove_cell(lay, idx, self.rect_w, self.gap,
                                          self.eps)
        except Exception as exc:
            self.undo_stack.pop()
            self._log("移除失败：%s" % exc)
            return
        self.selected = min(idx, len(new.cells) - 1) if new.cells else -1
        self._apply_edit(new, "已移除 #%02d" % (idx + 1))

    def on_caption_change(self, *_args) -> None:
        """One switch, three outputs: preview, clipboard EMF, exported pptx."""
        self.caption_on = self.cb_caption.isChecked()
        self.caption_mode = str(self.combo_cap.currentData() or "index")
        self.combo_cap.setEnabled(self.caption_on)
        self.canvas.set_caption(self.caption_on, self.caption_mode)
        if self.candidates:
            self._log("图片注释：%s%s" % (
                "开启" if self.caption_on else "关闭",
                "（%s）" % LABELS.get(self.caption_mode, "")
                if self.caption_on else ""))

    # --------------------------------------------- WPS in-place layout
    def _install_hotkeys(self) -> None:
        """Global Ctrl+Alt+P / Ctrl+Alt+Z.

        WPS drops its picture selection the moment its window loses focus, so
        switching here to click a button would lose exactly the selection we
        want to lay out. RegisterHotKey keeps it intact.
        """
        self._hotkeys: list = []
        if os.environ.get("PHOTO_WALL_HEADLESS"):
            return
        try:
            import ctypes
            self._hotkey_filter = _HotkeyFilter({
                HOTKEY_LAYOUT: self.wps_layout_in_slide,
                HOTKEY_UNDO: self.wps_undo_layout,
            })
            QApplication.instance().installNativeEventFilter(self._hotkey_filter)
            mods = _MOD_CONTROL | _MOD_ALT | _MOD_NOREPEAT
            taken = []
            for hotkey_id, key in ((HOTKEY_LAYOUT, "P"), (HOTKEY_UNDO, "Z")):
                if ctypes.windll.user32.RegisterHotKey(None, hotkey_id, mods,
                                                       ord(key)):
                    self._hotkeys.append(hotkey_id)
                else:
                    taken.append("Ctrl+Alt+" + key)
            if taken:
                self._log("热键被别的程序占用了：%s（按钮仍然可用）"
                          % "、".join(taken))
        except Exception as exc:
            self._log("注册全局热键失败（按钮仍然可用）：%s" % exc)

    def _release_hotkeys(self) -> None:
        if not getattr(self, "_hotkeys", None):
            return
        try:
            import ctypes
            for hotkey_id in self._hotkeys:
                ctypes.windll.user32.UnregisterHotKey(None, hotkey_id)
        except Exception:
            pass
        self._hotkeys = []

    def on_line_mode_toggled(self, on: bool) -> None:
        """顶栏「画线模式」开关：开 = 接管幻灯片里的滚轮，关 = 还回去。"""
        if line_mode is None:
            # 回弹按钮时先断信号，否则 setChecked(False) 会再进来一次
            self.btn_line.blockSignals(True)
            self.btn_line.setChecked(False)
            self.btn_line.blockSignals(False)
            self._log("画线模式不可用：这台机器上没有加载到鼠标钩子模块")
            return
        if on:
            ok, msg = line_mode.start()
            if not ok:
                # 装不上就把按钮弹回去，别让界面显示成一个假的开启状态
                self.btn_line.blockSignals(True)
                self.btn_line.setChecked(False)
                self.btn_line.blockSignals(False)
                self._log("画线模式开启失败：%s" % msg)
                self.lbl_status.setText("画线模式开启失败")
                return
            self._log("画线模式已开启 —— 滚轮=上下移动，Shift+滚轮=左右移动，"
                      "Ctrl+滚轮=原生粗调；版式加 4 个边界桩防翻页")
            self._log("现在切到 PowerPoint / WPS 演示里画线，本窗口可以最小化")
            self.lbl_status.setText("画线模式已开启")
        else:
            line_mode.stop()
            self._log("画线模式已关闭，滚轮恢复 PowerPoint 原来的行为")
            self.lbl_status.setText("画线模式已关闭")

    def wps_layout_in_slide(self) -> None:
        """Re-flow the pictures that already sit on the active WPS slide."""
        self.lbl_status.setText("正在读取 WPS 里的图片…")
        QApplication.processEvents()
        try:
            rep = wps_layout.run(
                gap_cm=self.sp_gap.value(),
                eps=self.eps,
                max_spread=self.max_spread,
                max_per_row=int(self.sp_maxrow.value()),
                log=self._log)
        except wps_layout.WpsError as exc:
            text = str(exc)
            self._log("WPS 原地排版未执行：%s" % text.replace("\n", " "))
            self.lbl_status.setText("WPS 原地排版未执行")
            QMessageBox.warning(self, "WPS 原地排版", text)
            return
        except Exception as exc:                        # pragma: no cover
            self._log("WPS 原地排版出错：%r" % exc)
            self.lbl_status.setText("WPS 原地排版出错")
            QMessageBox.critical(self, "WPS 原地排版", "意外错误：%s" % exc)
            return

        where = "选中的" if rep.source == "selection" else "整页的"
        crop = ("，%d 张裁切填充" % rep.cropped) if rep.cropped else "，无裁切"
        self._log("WPS 原地排版完成：%s%d 张，%d 行%s" % (
            where, rep.count, rep.rows, crop))
        self.lbl_status.setText(
            "WPS 已排 %d 张 —— 回 WPS 看效果，Ctrl+Alt+Z 可还原" % rep.count)

    def wps_undo_layout(self) -> None:
        """Put the pictures back where they were before the last layout."""
        try:
            count = wps_layout.undo_last()
        except wps_layout.WpsError as exc:
            self._log("还原未执行：%s" % str(exc).replace("\n", " "))
            self.lbl_status.setText("没有可还原的 WPS 排版")
            return
        self._log("已把 %d 张图片还原到排版前的位置" % count)
        self.lbl_status.setText("已还原 %d 张图片" % count)

    def closeEvent(self, event) -> None:
        """Release the hidden PowerPoint kept alive as clipboard owner.

        shutdown() degrades the clipboard to one clean bitmap first, so a
        paste attempted after the window closes is still a single picture.
        The last active preset is remembered here so the next launch starts
        with the same parameters.
        """
        try:
            if self._active_preset or self.preset_store.path.exists():
                self.preset_store.set_active(self._active_preset)
        except Exception as exc:
            self._log("保存预设状态失败：%s" % exc)
        try:
            import native_group
            native_group.shutdown()
        except Exception as exc:
            self._log("关闭后台 PowerPoint 时出错：%s" % exc)
        self._release_hotkeys()
        # 关窗就一定要把全局鼠标钩子摘掉，否则它会挂在这个已经消失的
        # 窗口的进程里继续吃滚轮。
        if line_mode is not None:
            try:
                line_mode.stop()
            except Exception as exc:
                self._log("关闭画线模式时出错：%s" % exc)
        super().closeEvent(event)

    def on_compat_change(self, on: bool) -> None:
        """Button label/tooltip always reflect which clipboard mode is live."""
        self.btn_copy.setText(COPY_LABEL_EMF if on else COPY_LABEL_GROUP)
        badge = getattr(self, "lbl_mode", None)   # header may not exist yet
        if badge is not None:
            badge.setText("兼容 EMF" if on else "原生组合")
        if on:
            self.btn_copy.setToolTip(
                "兼容模式：EMF 图元，PowerPoint / WPS / Word 都能粘贴。"
                "粘贴后是单个图片，可能需「取消组合」才能拆开。")
        else:
            self.btn_copy.setToolTip(
                "把当前方案做成 1 个 PowerPoint 原生组合放进剪贴板。\n"
                "Ctrl+V 后是单个组合；右键「组合 → 取消组合」，"
                "每张照片、每条注释都能独立编辑。")

    def _reset_copy_label(self) -> None:
        self.btn_copy.setText(COPY_LABEL_EMF if self.cb_compat.isChecked()
                              else COPY_LABEL_GROUP)

    def copy_to_ppt(self) -> None:
        """Copy the CURRENT candidate.

        Default = native msoGroup (one group, ungroup -> editable pictures).
        Compatibility checkbox, or a COM failure, falls back to the F3b EMF.
        No modal dialog: the next action is Alt+Tab into PowerPoint, so feedback
        goes to the status line, the log and the button label.
        """
        if not self.candidates:
            QMessageBox.warning(self, "提示", "请先点「开始排版」")
            return
        idx = max(0, self.combo.currentIndex())
        lay = self.candidates[idx]

        if self.cb_compat.isChecked():
            self._copy_emf(lay)
            return

        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        self.btn_copy.setEnabled(False)
        QApplication.processEvents()
        report, error = None, ""
        try:
            report = self._copy_group(idx)
        except Exception as exc:
            error = "%s: %s" % (type(exc).__name__, exc)
        finally:
            QApplication.restoreOverrideCursor()
            self.btn_copy.setEnabled(True)

        if report is None:
            self._log("原生组合复制不可用（%s）\n自动改用兼容模式（EMF 图元）"
                      % error)
            self._copy_emf(lay, fallback=True)
            return

        cap_text = ("%s · %s" % ("开启", LABELS.get(self.caption_mode, ""))
                    if self.caption_on else "关闭")
        shapes = [n for n in report["formats"] if "Internal Shapes" in n]
        size_note = ("铺满 16:9 页面" if report["size_mode"] == "fit"
                     else "精确矩形尺寸")
        self._log("已复制为 1 个可编辑组合（%s）：%d 个子对象（%d 张独立图片 "
                  "+ %d 个注释文本框），%.2f × %.2f cm" % (
                      size_note, report["children"], report["pictures"],
                      report["textboxes"], report["width_cm"],
                      report["height_cm"]))
        self._log("剪贴板原生格式：%s　注释：%s" % (
            " / ".join(shapes) or "（未检测到）", cap_text))
        self._log("临时底稿：%s" % report["pptx"])
        self.lbl_status.setText(
            '<div style="color:#15803D;font-size:13px;line-height:1.6">'
            '<b>已复制为 1 个组合，去 PowerPoint 按 Ctrl+V</b>　'
            '%d 张独立图片 + %d 条注释，%s（%.2f × %.2f cm）。<br>'
            '粘贴后右键 <b>「组合 → 取消组合」</b>，即可逐张换图 / 裁剪 / '
            '改注释文字。<br>请在本窗口关闭前完成粘贴；WPS 请勾「兼容模式」。</div>' % (
                report["pictures"], report["textboxes"], size_note,
                report["width_cm"], report["height_cm"]))
        self.btn_copy.setText("✓ 已复制组合，去 PPT 里 Ctrl+V")
        QTimer.singleShot(2800, self._reset_copy_label)

    def _copy_group(self, idx: int) -> dict:
        """Native PowerPoint group via a hidden, private COM instance."""
        import native_group
        path = self._write_layout_json()
        cap = self.caption_mode if self.caption_on else "off"
        self._log("正在后台生成 PowerPoint 原生组合…")
        return native_group.copy_as_group(
            layout_path=path, candidate=idx, caption=cap,
            size_mode=str(self.combo_size.currentData() or "fit"),
            out_dir=ROOT / self.cfg.get("out_dir", "out"))

    def _copy_emf(self, lay, fallback: bool = False) -> None:
        """F3b compatibility path: one EMF metafile, no COM needed."""
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        self.btn_copy.setEnabled(False)
        QApplication.processEvents()
        try:
            import clipboard_ppt
            report = clipboard_ppt.copy_layout(
                lay, self.rect_w, self.rect_h,
                caption_on=self.caption_on,
                caption_mode=self.caption_mode,
                px_per_cm=float(self.cfg.get("clipboard_px_per_cm", 120)),
                out_dir=ROOT / self.cfg.get("out_dir", "out"),
                hwnd=int(self.winId()),
                cache=self._clip_cache)
        except Exception:
            msg = traceback.format_exc()
            self._log("复制失败：\n" + msg)
            QMessageBox.critical(self, "复制失败", msg[-800:])
            return
        finally:
            QApplication.restoreOverrideCursor()
            self.btn_copy.setEnabled(True)

        hdr = (report.get("inspect") or {}).get("emf_header") or {}
        frame = hdr.get("frame_0p01mm") or [0, 0, 0, 0]
        self._log("%s已复制 EMF 图元：%d 张照片，%s 条记录，"
                  "图元框架 %.1f × %.1f cm" % (
                      "（兼容模式）" if not fallback else "（自动降级）",
                      report["cells"], hdr.get("records", "?"),
                      frame[2] / 1000.0, frame[3] / 1000.0))
        self._log("整版备用图片：%s" % report["png"])
        if report.get("emf_error"):
            self._log("警告：图元生成失败，已降级为位图：%s" %
                      report["emf_error"])
        self.lbl_status.setText(
            '<div style="color:#15803D;font-size:13px;line-height:1.6">'
            '<b>已复制%s，去 PowerPoint / WPS 按 Ctrl+V 粘贴</b>　'
            '共 %d 张。此模式粘贴后是单个图片，不是原生组合；'
            '如需解组后逐张编辑，请取消勾选「兼容模式」'
            '或直接用「导出 PPTX」。</div>' % (
                "（自动降级的 EMF 图元）" if fallback else "（EMF 图元）",
                report["cells"]))
        self.btn_copy.setText("✓ 已复制，去 PPT 里 Ctrl+V")
        QTimer.singleShot(2800, self._reset_copy_label)

    # -------------------------------------------------------------- export
    def _write_layout_json(self) -> Path:
        cfg = dict(self.cfg)
        cfg["rect_cm"] = {"w": self.rect_w, "h": self.rect_h}
        cfg["gap_cm"] = self.gap
        cfg["eps"] = self.eps
        cfg["max_row_spread"] = self.max_spread
        cfg["max_per_row"] = self.sp_maxrow.value()
        cfg["candidates"] = self.sp_topk.value()
        cfg["export"] = self._style_export_cfg()
        hist: dict = {}
        for m in self.metas:
            k = "%.4f" % m.ratio
            hist[k] = hist.get(k, 0) + 1
        meta = {
            "source_kind": "gui_selection",
            "source_dir": str(Path(self.paths[0]).parent) if self.paths else "",
            "total_available": len(self.metas),
            "used": len(self.metas),
            "exif_rotated": sum(1 for m in self.metas if m.rotated),
            "ratio_hist": dict(sorted(hist.items(), key=lambda kv: -kv[1])),
            "sampled": False,
            "seed": None,
            "stratified": False,
            "limit": 0,
            "picked_idx": [],
        }
        payload = {
            "config": cfg,
            "meta": meta,
            "photos": [asdict(m) for m in self.metas],
            "candidates": [c.as_dict() for c in self.candidates],
        }
        out = ROOT / self.cfg.get("out_dir", "out")
        out.mkdir(parents=True, exist_ok=True)
        path = out / "layout_gui.json"
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                        encoding="utf-8")
        return path

    def export_pptx(self) -> None:
        if not self.candidates:
            QMessageBox.warning(self, "提示", "请先点「开始排版」")
            return
        idx = self.combo.currentIndex()
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        self._log("正在导出 PPTX…")
        QApplication.processEvents()
        old_argv = sys.argv
        try:
            layout_path = self._write_layout_json()
            import export_pptx
            cap = self.caption_mode if self.caption_on else "off"
            sys.argv = ["export_pptx.py",
                        "--layout", str(layout_path),
                        "--tag", "gui",
                        "--candidate", str(idx),
                        "--caption", cap]
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                export_pptx.main()
            sys.argv = old_argv
            text = buf.getvalue().strip()
            for line in text.splitlines():
                self._log(line)
            dst = ROOT / self.cfg.get("out_dir", "out") / "photo_wall_gui.pptx"
            alt = dst.with_name("photo_wall_gui_new.pptx")
            shown = alt if ("NOTE:" in text and alt.exists()) else dst
            QApplication.restoreOverrideCursor()
            ans = QMessageBox.question(
                self, "导出完成",
                "已生成可编辑 PPTX：\n%s\n\n"
                "每张照片都是独立图片，图片注释%s，可全选复制粘贴到汇报页。\n\n"
                "现在打开输出文件夹？" % (
                    shown, "已开启（左上角）" if self.caption_on else "已关闭"),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes)
            if ans == QMessageBox.StandardButton.Yes:
                self.open_out()
        except Exception:
            sys.argv = old_argv
            QApplication.restoreOverrideCursor()
            msg = traceback.format_exc()
            self._log("导出失败：\n" + msg)
            QMessageBox.critical(self, "导出失败", msg[-800:])

    def open_out(self) -> None:
        out = ROOT / self.cfg.get("out_dir", "out")
        out.mkdir(parents=True, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(out)))


def main() -> None:
    app = QApplication(sys.argv)
    app.setApplicationName("MWL工具")
    _setup_font(app)
    win = MainWindow()
    win.show()
    win.raise_()
    win.activateWindow()
    try:
        (ROOT / "gui_started.log").write_text(
            "started=%s pid=%s\n" % (datetime.now().isoformat(), os.getpid()),
            encoding="utf-8")
    except Exception:
        pass
    sys.exit(app.exec())


if __name__ == "__main__":
    try:
        _ensure_streams()
        main()
    except Exception:
        _fatal(traceback.format_exc())
        raise
