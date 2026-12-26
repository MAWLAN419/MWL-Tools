# -*- coding: utf-8 -*-
"""画线模式的“边界桩”。

画线模式开着时，在当前页（幻灯片）的四角临时放 4 个极远、透明的小图形
（距幻灯片边界 4000 pt）。WPS 的可见内容范围会把它们算进去，滚轮做原生
上下滚动时不容易碰到页边、翻到上一页/下一页（实测 4000pt 可多滚约 27 格才翻）。

关掉画线模式时按名字前缀把 4 个全部删掉，版面恢复原样。
1.7.10：改放在 slide.Shapes（不是版式）：实测版式里的远图形在 WPS 里有时不被算进
滚动范围（1 格就翻），而 slide 上的同样 4 个能稳定把翻页推迟到 28 格。
"""

PREFIX = "MWL画线边界_"
FAR = 4000.0          # pt；实测 4000pt 在 100% 缩放下可多滚约 27 格才翻页
THICK = 2.0


def _is_ours(sh) -> bool:
    try:
        return str(sh.Name).startswith(PREFIX)
    except Exception:
        return False


def _layouts(pres):
    out = []
    try:
        cl = pres.SlideMaster.CustomLayouts
        for i in range(1, int(cl.Count) + 1):
            out.append(cl(i))
    except Exception:
        pass
    return out


def _delete_ours(shapes) -> int:
    removed = 0
    try:
        for i in range(int(shapes.Count), 0, -1):
            try:
                sh = shapes.Item(i)
                if _is_ours(sh):
                    sh.Delete()
                    removed += 1
            except Exception:
                pass
    except Exception:
        pass
    return removed


def ensure(app) -> int:
    """给当前 slide 的版式补上 4 个边界桩；已有的不重复加。返回新加个数。"""
    try:
        win = app.ActiveWindow
        slide = win.View.Slide
        shs = slide.Shapes
        pres = app.ActivePresentation
        W = float(pres.PageSetup.SlideWidth)
        H = float(pres.PageSetup.SlideHeight)
    except Exception:
        return 0

    have = set()
    try:
        for i in range(1, int(shs.Count) + 1):
            nm = str(shs.Item(i).Name)
            if nm.startswith(PREFIX):
                have.add(nm[len(PREFIX):])
    except Exception:
        pass

    corners = {
        "L": (-FAR, -FAR),
        "R": (W + FAR, -FAR),
        "T": (-FAR, H + FAR),
        "B": (W + FAR, H + FAR),
    }
    added = 0
    for key, (x, y) in corners.items():
        if key in have:
            continue
        try:
            sh = shs.AddShape(1, x, y, THICK, THICK)   # msoShapeRectangle
            sh.Name = PREFIX + key
            try:
                sh.Fill.Visible = 0
            except Exception:
                pass
            try:
                sh.Line.Visible = 0
            except Exception:
                pass
            added += 1
        except Exception:
            pass
    return added


def clear(app) -> int:
    """删掉所有带前缀的边界桩：所有版式 + 所有幻灯片（清理解锁搬回的漏网）。"""
    try:
        pres = app.ActivePresentation
    except Exception:
        return 0
    removed = 0
    for layout in _layouts(pres):
        try:
            removed += _delete_ours(layout.Shapes)
        except Exception:
            pass
    try:
        n = int(pres.Slides.Count)
    except Exception:
        n = 0
    for j in range(1, n + 1):
        try:
            removed += _delete_ours(pres.Slides(j).Shapes)
        except Exception:
            pass
    return removed


def count(app) -> int:
    """现在有多少个带前缀的边界桩（测试/排查用；幻灯片上的 + 万一版式里的也数）。"""
    try:
        pres = app.ActivePresentation
    except Exception:
        return 0
    n = 0
    try:
        for j in range(1, int(pres.Slides.Count) + 1):
            shs = pres.Slides(j).Shapes
            for i in range(1, int(shs.Count) + 1):
                if _is_ours(shs(i)):
                    n += 1
    except Exception:
        pass
    for layout in _layouts(pres):
        try:
            for i in range(1, int(layout.Shapes.Count) + 1):
                if _is_ours(layout.Shapes(i)):
                    n += 1
        except Exception:
            pass
    return n
