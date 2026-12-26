"""Generate demo photos in common phone-camera ratios.

Each demo image contains a perfect circle and a square grid, so any
non-uniform stretch is immediately visible as an ellipse / skewed grid.
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

SPECS = [
    ("01_4x3", 1200, 900, (214, 232, 246)),
    ("02_3x4", 900, 1200, (246, 228, 214)),
    ("03_16x9", 1440, 810, (222, 240, 224)),
    ("04_9x16", 810, 1440, (236, 224, 242)),
    ("05_1x1", 1000, 1000, (246, 240, 214)),
    ("06_3x2", 1200, 800, (214, 240, 238)),
    ("07_2x1", 1400, 700, (242, 222, 226)),
    ("08_21x9", 1680, 720, (224, 232, 246)),
    ("09_4x5", 900, 1125, (232, 240, 220)),
]


def _font(size: int):
    for path in ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/segoeui.ttf"):
        try:
            return ImageFont.truetype(path, size)
        except OSError:
            continue
    return ImageFont.load_default()


def _draw_one(name: str, w: int, h: int, bg) -> Image.Image:
    img = Image.new("RGB", (w, h), bg)
    d = ImageDraw.Draw(img)
    step = max(60, round(min(w, h) / 10))
    grid = tuple(min(255, c + 22) for c in bg)
    for x in range(0, w, step):
        d.line([(x, 0), (x, h)], fill=grid, width=2)
    for y in range(0, h, step):
        d.line([(0, y), (w, y)], fill=grid, width=2)

    r = min(w, h) * 0.27
    cx, cy = w / 2, h / 2
    dark = tuple(max(0, int(c * 0.45)) for c in bg)
    d.ellipse([cx - r, cy - r, cx + r, cy + r], outline=dark, width=8)
    d.line([(cx - r, cy), (cx + r, cy)], fill=dark, width=3)
    d.line([(cx, cy - r), (cx, cy + r)], fill=dark, width=3)

    fs = max(28, round(min(w, h) * 0.11))
    f = _font(fs)
    label = name.split("_", 1)[1].replace("x", ":")
    d.text((int(w * 0.05), int(h * 0.05)), name.split("_")[0], fill=dark, font=_font(fs * 2))
    d.text((int(w * 0.05), int(h * 0.88)), label + "  ratio", fill=dark, font=f)
    d.text((int(w * 0.05), int(h * 0.05) + fs * 2.2), "circle + grid", fill=dark, font=_font(max(16, fs // 2)))
    return img


def ensure_demo(folder: Path) -> list[Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = []
    for name, w, h, bg in SPECS:
        p = folder / (name + ".jpg")
        if not p.exists():
            _draw_one(name, w, h, bg).save(p, "JPEG", quality=88)
        out.append(p)
    return out


if __name__ == "__main__":
    here = Path(__file__).resolve().parent
    files = ensure_demo(here / "demo")
    print("demo images:", len(files))
