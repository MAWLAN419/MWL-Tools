# -*- coding: utf-8 -*-
"""把当前页 / 选中的几页导出成一个**独立的 .pptx**。

为什么不用剪贴板：`Slides.Copy()` + `Paste()` 会占用用户的剪贴板，还会把
主题、母版、图片关系搞丢一半。这里走的是"整份另存一份副本 → 删掉不要的页
→ 另存为目标文件"，全程只用文件，不碰剪贴板（实测 WPS 可用）。

几个实测结论（2026-12-14）：
  * Presentation.SaveCopyAs(path)      ✅ 副本另存
  * Presentations.Open(path, False, False, False)  ✅ 隐藏打开，不弹窗
  * Slides(i).Delete()                 ✅ 删页
  * Slide.Export / SaveAs(pdf, 32)     ✅ 但本项目只导出 pptx，没用上
  * ExportAsFixedFormat                ❌ WPS 报 TypeError，别用
"""
from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import List, Optional

from wps_layout import WpsError, active_slide, connect

# ppSelectionSlides / ppSelectionShapes / ppSelectionText
PP_SELECTION_SLIDES = 1
PP_SELECTION_SHAPES = 2
PP_SELECTION_TEXT = 3

PP_ALERTS_NONE = 0


def _current_index(app) -> int:
    try:
        return int(app.ActiveWindow.View.Slide.SlideIndex)
    except Exception as exc:
        raise WpsError("读不到当前页，先点一下幻灯片区域再试。") from exc


def _selected_indices(app) -> List[int]:
    """用户在缩略图/浏览视图里选中的页；拿不到就返回空列表。

    实测：普通视图里什么都没选时，SlideRange 会给出当前这一页（Count=1）；
    在浏览视图里多选时给出 N 页。这条路径对两种视图都成立，所以优先用它。
    """
    out: List[int] = []
    try:
        rng = app.ActiveWindow.Selection.SlideRange
        n = int(rng.Count)
        for i in range(1, n + 1):
            out.append(int(rng(i).SlideIndex))
    except Exception:
        return []
    return out


def parse_pages(text: str, total: int) -> List[int]:
    """'3' / '3-7' / '1,3,5' / '5-' / '3-7,9' -> [3, 4, ...]（已去重排序）。"""
    text = (text or "").strip()
    if not text:
        return []
    out = set()
    for chunk in text.replace("，", ",").split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        if "-" in chunk:
            a, _, b = chunk.partition("-")
            try:
                start = int(a) if a.strip() else 1
                end = int(b) if b.strip() else total
            except ValueError:
                continue
        else:
            try:
                start = end = int(chunk)
            except ValueError:
                continue
        for p in range(min(start, end), max(start, end) + 1):
            if 1 <= p <= total:
                out.add(p)
    return sorted(out)


def target_path(pres, pages: List[int]) -> Path:
    """<文档目录>\\导出\\<文档名>_第N页.pptx（重名自动加 -2）。"""
    try:
        full = str(pres.FullName or "")
    except Exception:
        full = ""
    try:
        folder = str(pres.Path or "")
    except Exception:
        folder = ""
    if not folder:
        # 未保存的文档没有路径，退到"文档"文件夹
        cand = Path(full).parent if full and ("\\" in full or "/" in full) else None
        folder = str(cand or (Path.home() / "Documents"))
    stem = Path(full).stem if full and ("\\" in full or "/" in full) else ""
    if not stem:
        try:
            stem = str(pres.Name or "演示文稿")
        except Exception:
            stem = "演示文稿"
    if len(pages) == 1:
        label = "第%d页" % pages[0]
    else:
        label = "第%d-%d页（%d页）" % (pages[0], pages[-1], len(pages))
    out_dir = Path(folder) / "导出"
    base = out_dir / ("%s_%s.pptx" % (stem, label))
    path = base
    n = 2
    while path.exists():
        path = base.with_name("%s-%d.pptx" % (base.stem, n))
        n += 1
    return path


def _open_folder(path: Path) -> None:
    try:
        subprocess.Popen(["explorer", "/select,", str(path)])
    except Exception:
        pass


def run(mode: str = "current", pages: str = "", open_folder: bool = True,
        log=None) -> dict:
    """导出并把结果描述返回给桥。

    mode: "current" 当前页 | "selection" 选中的页（没有选中就是当前页）
          | "pages" 按 pages 参数（"3-7" 之类）
    """
    say = log or (lambda *a, **k: None)
    app = connect()
    pres, slide = active_slide(app)
    try:
        total = int(pres.Slides.Count)
    except Exception as exc:
        raise WpsError("读不到页数：%s" % exc) from exc
    if total <= 0:
        raise WpsError("这份演示文稿还没有任何一页。")

    mode = (mode or "current").strip().lower()
    if mode == "pages":
        wanted = parse_pages(pages, total)
        if not wanted:
            raise WpsError("页码写成这样看不懂：%r\n例：3、3-7、1,3,5、5-" % pages)
    elif mode == "selection":
        wanted = _selected_indices(app) or [_current_index(app)]
    else:
        wanted = [_current_index(app)]

    wanted = sorted({p for p in wanted if 1 <= p <= total})
    if not wanted:
        raise WpsError("没有可导出的页。")

    out = target_path(pres, wanted)
    out.parent.mkdir(parents=True, exist_ok=True)

    tmpdir = Path(tempfile.mkdtemp(prefix="pw_exp_"))
    copy_path = tmpdir / "copy.pptx"
    copy = None
    old_alerts = None
    try:
        pres.SaveCopyAs(str(copy_path))
        try:
            old_alerts = app.DisplayAlerts
            app.DisplayAlerts = PP_ALERTS_NONE      # 别弹"是否覆盖/是否保存"
        except Exception:
            old_alerts = None
        copy = app.Presentations.Open(str(copy_path), False, False, False)
        keep = set(wanted)
        for i in range(int(copy.Slides.Count), 0, -1):
            if i not in keep:
                copy.Slides(i).Delete()
        copy.SaveAs(str(out))
        say("导出：%s -> %s（%d 页）" % (pres.Name, out, len(keep)))
    except WpsError:
        raise
    except Exception as exc:
        raise WpsError("导出失败：%s" % exc) from exc
    finally:
        try:
            if copy is not None:
                copy.Saved = True
                copy.Close()
        except Exception:
            pass
        try:
            if old_alerts is not None:
                app.DisplayAlerts = old_alerts
        except Exception:
            pass
        shutil.rmtree(tmpdir, ignore_errors=True)

    if not out.exists():
        raise WpsError("导出没成功：没生成文件 %s" % out)
    if open_folder:
        _open_folder(out)
    return {"path": str(out), "count": len(wanted), "pages": wanted,
            "folder": str(out.parent)}
