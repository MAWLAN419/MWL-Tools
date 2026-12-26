"""photo_wall / named parameter presets.

Pure Python on purpose: no Qt and no PowerPoint COM here, so the whole module
can be exercised headlessly and the CLI could reuse it later.

A preset captures every knob in the tool window that affects the *result*:

    rectangle W x H, uniform gap, stretch limit eps, row-height spread limit,
    max photos per row, number of candidates, auto-height,
    caption on/off + caption mode, compatibility mode, paste size mode,
    and (F3e) the export style: page ratio / custom page size, margin,
    hairline border, and the wall's position on the slide.

Storage is a small UTF-8 JSON file next to the app (presets.json).  Built-in
presets are merged in on every load, so shipping a new one never requires the
user to delete their file.  Built-ins cannot be deleted or overwritten; saving
while one is selected creates a new named preset instead.
"""
from __future__ import annotations

import json
import os
import tempfile
from pathlib import Path

from caption import MODES

ROOT = Path(__file__).resolve().parent
VERSION = 1
CUSTOM = "__custom__"                 # pseudo entry: params edited but unsaved
ACTIVE_NONE = ""                      # no preset was active last session

PAGES = ("16:9", "4:3", "custom")
ALIGNS = ("center", "topleft", "custom")
_HEX = "0123456789ABCDEF"


def _hex6(value) -> str:
    """A 6-digit RGB hex, or the default hairline grey for bad input."""
    s = str(value or "").strip().lstrip("#").upper()
    return (s if len(s) == 6 and all(c in _HEX for c in s)
            else DEFAULTS["border_color"])

# --------------------------------------------------------------------------
# Field contract.  Everything the GUI can change lives here.  Note eps and
# max_spread are stored as FRACTIONS (0.05 == 5%), never as percentages: the
# % / fraction conversion belongs to the UI layer only.
# --------------------------------------------------------------------------
PARAM_KEYS = (
    "rect_w", "rect_h", "gap", "eps", "max_spread",
    "max_per_row", "candidates", "auto_height",
    "caption_on", "caption_mode", "compat", "size_mode",
    # ---- F3e export style ----
    "page", "page_w", "page_h", "margin", "border_pt",
    "border_color", "align", "left_cm", "top_cm",
    "max_edge", "quality", "marks",
)

LIMITS = {
    "rect_w": (1.0, 60.0),
    "rect_h": (1.0, 60.0),
    "gap": (0.0, 5.0),
    "eps": (0.0, 0.20),
    "max_spread": (0.0, 1.0),
    "max_per_row": (1, 30),
    "candidates": (1, 5),
    "page_w": (5.0, 120.0),
    "page_h": (5.0, 120.0),
    "margin": (0.0, 10.0),
    "border_pt": (0.0, 6.0),
    "left_cm": (0.0, 100.0),
    "top_cm": (0.0, 100.0),
    "max_edge": (0, 6000),
    "quality": (50, 100),
}

DEFAULTS = {
    "rect_w": 24.0,
    "rect_h": 18.0,
    "gap": 0.25,
    "eps": 0.05,
    "max_spread": 0.10,
    "max_per_row": 6,
    "candidates": 3,
    "auto_height": False,
    "caption_on": True,
    "caption_mode": "index",
    "compat": False,
    "size_mode": "fit",
    "page": "16:9",
    "page_w": 33.87,
    "page_h": 19.05,
    "margin": 0.8,
    "border_pt": 0.75,
    "border_color": "E5E7EB",
    "align": "center",
    "left_cm": 0.0,
    "top_cm": 0.0,
    "max_edge": 2000,
    "quality": 88,
    "marks": False,
}

BOOL_KEYS = ("auto_height", "caption_on", "compat", "marks")
INT_KEYS = ("max_per_row", "candidates", "max_edge", "quality")
ENUM_KEYS = {"caption_mode": MODES, "size_mode": ("fit", "exact"),
             "page": PAGES, "align": ALIGNS}


class PresetError(ValueError):
    """Invalid preset name or corrupt-but-unrecoverable operation."""


def _clamp(v, lo, hi):
    return max(lo, min(hi, v))


def normalize_params(raw: dict | None) -> dict:
    """Return a complete, validated param dict.

    Unknown keys are ignored (forward/backward compatibility), missing keys
    fall back to DEFAULTS, and out-of-range numbers are clamped rather than
    rejected -- a hand-edited presets.json must never crash the window.
    """
    raw = raw or {}
    out = dict(DEFAULTS)
    for key in PARAM_KEYS:
        if key not in raw:
            continue
        val = raw[key]
        if key in BOOL_KEYS:
            out[key] = bool(val)
        elif key in ENUM_KEYS:
            out[key] = (val if val in ENUM_KEYS[key]
                        else DEFAULTS[key])
        elif key == "border_color":
            out[key] = _hex6(val)
        elif key in INT_KEYS:
            try:
                out[key] = int(_clamp(int(val), *LIMITS[key]))
            except (TypeError, ValueError):
                pass
        else:
            try:
                out[key] = float(_clamp(float(val), *LIMITS[key]))
            except (TypeError, ValueError):
                pass
    return out


def from_config(cfg: dict) -> dict:
    """Build a param dict from config.json (the app's original defaults)."""
    ex = cfg.get("export", {}) or {}
    cap = str(ex.get("caption", "index"))
    has_xy = ex.get("left_cm") is not None or ex.get("top_cm") is not None
    return normalize_params({
        "rect_w": cfg.get("rect_cm", {}).get("w"),
        "rect_h": cfg.get("rect_cm", {}).get("h"),
        "gap": cfg.get("gap_cm"),
        "eps": cfg.get("eps"),
        "max_spread": cfg.get("max_row_spread"),
        "max_per_row": cfg.get("max_per_row"),
        "candidates": cfg.get("candidates"),
        "caption_on": cap != "off",
        "caption_mode": cap if cap in MODES else "index",
        "page": ex.get("page", "16:9"),
        "page_w": ex.get("page_w_cm"),
        "page_h": ex.get("page_h_cm"),
        "margin": ex.get("margin_cm"),
        "border_pt": ex.get("border_pt"),
        "border_color": ex.get("border_color"),
        "align": "custom" if has_xy else "center",
        "left_cm": ex.get("left_cm"),
        "top_cm": ex.get("top_cm"),
        "max_edge": ex.get("max_edge_px"),
        "quality": ex.get("jpeg_quality"),
        "marks": ex.get("marks"),
    })


def builtin_presets(cfg: dict | None = None) -> list[dict]:
    """Ship a few opinionated starting points.

    The first one is ALWAYS the exact config.json state, so switching back to
    it is a true "factory reset" of the parameters.
    """
    base = from_config(cfg or {})
    # Heights below are the diagnosed zero-stretch heights for six 4:3
    # photos, so switching a preset does not immediately produce a wall of
    # red "cropped" markers.  For a different photo count/ratio, tick
    # "auto height" and the tool will recompute it.
    presets = [
        dict(name="默认 (config.json)", builtin=True,
             note="程序原始默认参数，改乱了随时切回来",
             params=base),
        dict(name="汇报页 24×12", builtin=True,
             note="6 张 4:3 照片实测零拉伸零裁切（2 行×3 张）；"
                  "序号注释 + 铺满粘贴，适合汇报页",
             params=normalize_params({**base, "rect_w": 24.0,
                                      "rect_h": 12.0, "gap": 0.25,
                                      "caption_on": True,
                                      "caption_mode": "index",
                                      "size_mode": "fit"})),
        dict(name="纯照片 24×12", builtin=True,
             note="关掉注释、粘贴严格按 W×H，方便自己在旁边排文字",
             params=normalize_params({**base, "rect_w": 24.0,
                                      "rect_h": 12.0,
                                      "caption_on": False,
                                      "size_mode": "exact"})),
        dict(name="紧凑三列 20×10", builtin=True,
             note="每行最多 3 张、窄间距（0.15 cm），整齐网格；"
                  "注释用序号+文件名",
             params=normalize_params({**base, "rect_w": 20.0,
                                      "rect_h": 10.0, "gap": 0.15,
                                      "max_per_row": 3,
                                      "caption_mode": "both"})),
        dict(name="竖版 18×20.5", builtin=True,
             note="竖向矩形、放宽容差到 8%，横竖混排 / 竖图多时更少裁切",
             params=normalize_params({**base, "rect_w": 18.0,
                                      "rect_h": 20.5, "gap": 0.30,
                                      "max_per_row": 4, "eps": 0.08,
                                      "caption_mode": "name"})),
    ]
    return presets


def default_path() -> Path:
    """Location of presets.json.

    PHOTO_WALL_PRESETS lets smoke tests redirect storage to a temp file so a
    test never destroys the user's real presets.
    """
    override = os.environ.get("PHOTO_WALL_PRESETS")
    return Path(override) if override else ROOT / "presets.json"


def valid_name(name: str) -> str:
    name = (name or "").strip()
    if not name:
        raise PresetError("预设名称不能为空")
    if len(name) > 40:
        raise PresetError("预设名称最多 40 个字")
    if name == CUSTOM or name.startswith("__"):
        raise PresetError("这个名称是保留字，请换一个")
    return name


class PresetStore:
    """Persistent, ordered collection of presets + the last active name."""

    def __init__(self, path: Path | None = None, cfg: dict | None = None):
        self.path = Path(path) if path else default_path()
        self.version = VERSION
        self.active = ACTIVE_NONE
        self._user: list[dict] = []
        self._builtins: list[dict] = []
        self.load(cfg)

    # ------------------------------------------------------------- load/save
    def load(self, cfg: dict | None = None) -> None:
        self._builtins = builtin_presets(cfg)
        self._user = []
        self.active = ACTIVE_NONE
        if not self.path.exists():
            return
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            if not isinstance(data, dict) or data.get("version") != VERSION:
                return
            self.active = str(data.get("active") or ACTIVE_NONE)
            for item in data.get("presets", []):
                if not isinstance(item, dict):
                    continue
                name = valid_name(str(item.get("name", "")))
                if self.get(name, include_builtin=True):
                    continue                       # built-in wins, no duplicates
                self._user.append({
                    "name": name,
                    "builtin": False,
                    "note": str(item.get("note", ""))[:120],
                    "params": normalize_params(item.get("params")),
                })
        except (OSError, ValueError, TypeError, PresetError):
            # A truncated / hand-broken presets.json must not stop the window.
            self._user = []
            self.active = ACTIVE_NONE

    def save(self) -> None:
        """Atomic write: a crash mid-write leaves the previous file intact."""
        data = {
            "version": VERSION,
            "active": self.active,
            "presets": [
                {"name": p["name"], "note": p.get("note", ""),
                 "params": p["params"]}
                for p in self._user
            ],
        }
        self.path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(prefix="presets_", suffix=".json",
                                   dir=str(self.path.parent))
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(data, fh, ensure_ascii=False, indent=2)
            os.replace(tmp, self.path)
        except Exception:
            try:
                os.unlink(tmp)
            except OSError:
                pass
            raise

    # --------------------------------------------------------------- queries
    @property
    def presets(self) -> list[dict]:
        """Built-ins first, then user presets in insertion order."""
        return list(self._builtins) + list(self._user)

    def names(self, include_builtin: bool = True) -> list[str]:
        return [p["name"] for p in self.presets
                if include_builtin or not p["builtin"]]

    def get(self, name: str, include_builtin: bool = True) -> dict | None:
        for p in self.presets:
            if p["name"] == name and (include_builtin or not p["builtin"]):
                return p
        return None

    def active_preset(self) -> dict | None:
        return self.get(self.active)

    # -------------------------------------------------------------- mutations
    def put(self, name: str, params: dict, note: str = "") -> dict:
        """Create or overwrite a USER preset. Built-ins are never overwritten."""
        name = valid_name(name)
        existing = self.get(name)
        if existing and existing["builtin"]:
            raise PresetError("内置预设不能覆盖，请换一个名称")
        entry = {
            "name": name,
            "builtin": False,
            "note": str(note or "")[:120],
            "params": normalize_params(params),
        }
        for i, p in enumerate(self._user):
            if p["name"] == name:
                self._user[i] = entry
                break
        else:
            self._user.append(entry)
        self.active = name
        self.save()
        return entry

    def delete(self, name: str) -> bool:
        """Return False for built-ins or unknown names."""
        target = self.get(name, include_builtin=False)
        if target is None:
            return False
        self._user = [p for p in self._user if p["name"] != name]
        if self.active == name:
            self.active = ACTIVE_NONE
        self.save()
        return True

    def set_active(self, name: str | None) -> None:
        self.active = str(name) if name else ACTIVE_NONE
        self.save()
