# -*- coding: utf-8 -*-
"""Local HTTP bridge between the WPS add-in and this Python project.

The add-in is a thin ribbon in WPS 演示; it cannot do image maths itself and
cannot read the Windows shell the way Python can.  So it just talks to this
tiny server, which owns the real work (wps_layout -> COM -> shapes).

Stdlib only: no Flask, no install step.  Run it with `pyw -3.12 wps_bridge.py`
(no console) or `py -3.12 wps_bridge.py` when debugging.

1.1.0 的几处改动，都是踩过的坑：

* 参数一律夹取：`maxrow=0`（夹取曾经用 ``if section.get(...)`` 被 0 骗过去）
  会让排版除零，`gap=nan` 会排出 NaN 宽高写进形状。现在 ``_num()`` 统一兜住。
* 请求来源检查：写操作曾经是裸 GET + ``Access-Control-Allow-Origin: *``，
  用户开着浏览器时任何网页都能改他正在编辑的演示文稿。现在带跨站 Origin /
  ``Sec-Fetch-Site: cross-site`` 的请求一律 403。
* ``/api/health``：不碰 COM 的探活。参数窗口以前先 ping，而 ping 会做完整
  COM 探测，排版算 40 秒时连窗口都打不开。
* 排版结果带回 warnings / cropped：组合提示以前只写日志，用户看不到。
* 日志轮转、配置原子写、``_port_owner()`` 能分清"自己的服务"和"别人占了端口"。
"""
from __future__ import annotations

import json
import math
import os
import socket
import sys
import threading
import time
import traceback
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from pw_version import SERVICE, VERSION

# 画线模式（滚轮只缩放）。纯 ctypes，import 没有副作用，也不会拉起窗口。
# 顶部静态 import 而不是函数里 import —— PyInstaller 打包时才收得进去。
try:
    import line_mode
except Exception:                     # pragma: no cover - 非 Windows 或缺文件
    line_mode = None

# 导出（另存副本 -> 删页 -> 另存）。同样是顶部静态 import，PyInstaller 才收得进去。
try:
    import wps_export
except Exception:                     # pragma: no cover - 缺文件
    wps_export = None

# 页面保护类工具（统一大小 / 快照 / 锁定位置）。同样静态 import 才能被 PyInstaller 收进去。
try:
    import wps_protect
except Exception:                     # pragma: no cover - 缺文件
    wps_protect = None


def _app_root() -> Path:
    """Frozen exe -> the folder holding the exe; source -> the script folder."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


ROOT = _app_root()
ADDIN_SRC = ROOT / "wps_addin"
PORT = 8619

CFG_PATH = ROOT / "config.json"
LOG_PATH = ROOT / "wps_bridge.log"
LOG_MAX_BYTES = 2 * 1024 * 1024
DEFAULTS = {"gap_cm": 0.25, "max_per_row": 6, "eps": 0.05, "max_spread": 0.10,
            "toast_scale": 0.4}
LIMITS = {"gap_cm": (0.0, 5.0), "max_per_row": (1, 12),
          "eps": (0.0, 1.0), "max_spread": (0.0, 2.0),
          "toast_scale": (0.25, 1.5)}

_LOCK = threading.Lock()          # COM is not thread safe, serialise every call
_LOG_LOCK = threading.Lock()
_STATE = {"addin_seen": 0.0, "last": ""}


# ------------------------------------------------------------------ helpers

def _log(msg: str) -> None:
    line = "%s  %s" % (time.strftime("%H:%M:%S"), msg)
    # pythonw 下 sys.stdout 是 None，直接 print 会抛 AttributeError，
    # 服务还没 serve_forever 就死了 —— 必须兜住。
    try:
        if sys.stdout is not None:
            print(line, flush=True)
    except Exception:
        pass
    with _LOG_LOCK:
        try:
            if LOG_PATH.exists() and LOG_PATH.stat().st_size > LOG_MAX_BYTES:
                try:
                    os.replace(LOG_PATH, LOG_PATH.with_suffix(".log.1"))
                except OSError:
                    pass
            with LOG_PATH.open("a", encoding="utf-8") as f:
                f.write(line + "\n")
        except OSError:
            pass
    _STATE["last"] = msg


def _num(raw, default, key: str):
    """把一个来自 HTTP 的数字夹进 LIMITS；NaN/inf/乱填一律回默认值。"""
    lo, hi = LIMITS[key]
    cast = int if isinstance(lo, int) else float
    if raw is None:
        return default
    try:
        v = cast(float(raw))
    except (TypeError, ValueError):
        return default
    if isinstance(v, float) and not math.isfinite(v):
        return default
    return max(lo, min(hi, v))


def _cfg() -> dict:
    try:
        data = json.loads(CFG_PATH.read_text(encoding="utf-8"))
    except Exception:
        data = {}
    section = data.get("wps") or {}
    out = dict(DEFAULTS)
    for k in DEFAULTS:
        if k in section:
            out[k] = _num(section[k], DEFAULTS[k], k)
    return out


def _save_cfg(values: dict) -> dict:
    try:
        data = json.loads(CFG_PATH.read_text(encoding="utf-8"))
    except Exception:
        data = {}
    section = dict(data.get("wps") or {})
    for k in DEFAULTS:
        raw = values.get(k)
        if raw is None:
            # 只传了一个参数时，另一个保持原值，不要被默认值顶掉
            raw = section.get(k, DEFAULTS[k])
        section[k] = _num(raw, DEFAULTS[k], k)
    data["wps"] = section
    text = json.dumps(data, ensure_ascii=False, indent=2)
    tmp = CFG_PATH.with_suffix(".json.tmp")
    try:
        tmp.write_text(text, encoding="utf-8")
        os.replace(tmp, CFG_PATH)      # 原子替换：写到一半崩了也不会留下半个文件
    except OSError as exc:
        _log("保存参数失败：%r" % exc)
        try:
            tmp.unlink()
        except OSError:
            pass
    return _cfg()


def _com(fn):
    """Run `fn` with COM initialised on this (worker) thread."""
    import pythoncom
    with _LOCK:
        pythoncom.CoInitialize()
        try:
            return fn()
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def _probe(fn, what: str):
    """_com 的静默版：失败时把原因写进日志，而不是只回一个 wps:false。"""
    try:
        return _com(fn)
    except Exception as exc:
        _log("%s 失败：%s" % (what, str(exc).replace("\n", " ")[:200]))
        return None


# -------------------------------------------------------------- endpoints

def api_health(_q) -> dict:
    """轻量探活：不碰 WPS、不碰 COM，随时可答。"""
    return {"ok": True, "service": SERVICE, "version": VERSION}


def api_ping(_q) -> dict:
    cfg = _cfg()

    def probe():
        import wps_layout
        app = wps_layout.connect()
        pres, slide = wps_layout.active_slide(app)
        pics, source = wps_layout.collect(app, slide)
        return {
            "doc": str(pres.Name),
            "path": str(pres.FullName),
            "slide": int(slide.SlideIndex),
            "pictures": len(wps_layout._pictures(slide.Shapes)),
            "selected": len(pics) if source == "selection" else 0,
        }

    if _LOCK.locked():
        # 正在排版：别排队，直接告诉前端"忙"
        info = None
        busy = True
    else:
        info = _probe(probe, "探测 WPS")
        busy = False
    return {
        "ok": True,
        "service": SERVICE,
        "version": VERSION,
        "wps": info is not None,
        "busy": busy,
        "gap_cm": cfg["gap_cm"],
        "max_per_row": cfg["max_per_row"],
        **({"doc": info["doc"], "path": info["path"], "slide": info["slide"],
            "pictures": info["pictures"], "selected": info["selected"]}
           if info else {"doc": "", "path": "", "slide": 0,
                         "pictures": 0, "selected": 0}),
        "addin_seen_ago": (time.time() - _STATE["addin_seen"]) if _STATE["addin_seen"] else None,
    }


def api_layout(q) -> dict:
    import wps_layout
    cfg = _cfg()
    if "gap" in q:
        cfg["gap_cm"] = _num(q["gap"][0], cfg["gap_cm"], "gap_cm")
    if "maxrow" in q:
        cfg["max_per_row"] = _num(q["maxrow"][0], cfg["max_per_row"], "max_per_row")

    def work():
        return wps_layout.run(gap_cm=cfg["gap_cm"], eps=cfg["eps"],
                              max_spread=cfg["max_spread"],
                              max_per_row=cfg["max_per_row"],
                              log=_log)

    try:
        rep = _com(work)
    except wps_layout.WpsError as exc:
        _log("排版失败：%s" % str(exc).replace("\n", " "))
        return {"ok": False, "error": str(exc)}
    except Exception as exc:                       # pragma: no cover
        _log("排版异常：%r\n%s" % (exc, traceback.format_exc()))
        return {"ok": False, "error": "意外错误：%s" % exc}

    return {"ok": True, "count": rep.count, "rows": rep.rows,
            "source": rep.source, "cropped": rep.cropped,
            "warnings": list(rep.warnings),
            "gap_cm": round(cfg["gap_cm"], 3)}


def api_undo(_q) -> dict:
    import wps_layout
    try:
        n = _com(wps_layout.undo_last)
    except wps_layout.WpsError as exc:
        return {"ok": False, "error": str(exc)}
    except Exception as exc:
        _log("撤销异常：%r\n%s" % (exc, traceback.format_exc()))
        return {"ok": False, "error": "意外错误：%s" % exc}
    return {"ok": True, "count": n}


# ------------------------------------------------------ 页面保护类工具
# 统一大小 / 本页快照 / 还原快照 / 锁定位置（看门线程）

_WATCH = {"thread": None}


def _ensure_watchdog() -> None:
    """「锁定位置」的看门线程：每 0.2 秒用 COM 比对一次当前页（另有鼠标盾）。"""
    th = _WATCH.get("thread")
    if th is not None and th.is_alive():
        return

    def loop():
        while True:
            time.sleep(0.2)
            try:
                if wps_protect is not None and wps_protect.has_locks():
                    _com(wps_protect.watchdog_tick)
            except Exception:
                pass

    th = threading.Thread(target=loop, name="pw-lock-watch", daemon=True)
    _WATCH["thread"] = th
    th.start()


def api_size(q) -> dict:
    """统一大小：把当前选中的图片统一成基准那张的尺寸。"""
    from wps_layout import WpsError
    if wps_protect is None:
        return {"ok": False, "error": "保护工具没加载到（wps_protect.py 缺失）"}
    base = (q.get("base", ["largest"])[0] or "largest").strip().lower()
    mode = (q.get("mode", ["both"])[0] or "both").strip().lower()
    try:
        rep = _com(lambda: wps_protect.unify_size(base=base, mode=mode))
    except WpsError as exc:
        return {"ok": False, "error": str(exc)}
    except Exception as exc:                       # pragma: no cover
        _log("统一大小异常：%r\n%s" % (exc, traceback.format_exc()))
        return {"ok": False, "error": "意外错误：%s" % exc}
    _log("统一大小：%s" % rep.get("msg"))
    return {"ok": True, **rep}


def api_snapshot(q) -> dict:
    """action: take（给当前页拍快照）/ restore（还原到快照）/ status。"""
    from wps_layout import WpsError
    if wps_protect is None:
        return {"ok": False, "error": "保护工具没加载到（wps_protect.py 缺失）"}
    action = (q.get("action", ["status"])[0] or "status").strip().lower()
    try:
        if action == "take":
            rep = _com(wps_protect.take_snapshot)
            rep["msg"] = "已给本页 %d 个对象拍了快照（%s）。" % (rep["count"], rep["when"])
        elif action == "restore":
            rep = _com(wps_protect.restore_snapshot)
        else:
            rep = _com(wps_protect.snapshot_status)
    except WpsError as exc:
        return {"ok": False, "error": str(exc)}
    except Exception as exc:                       # pragma: no cover
        _log("快照异常：%r\n%s" % (exc, traceback.format_exc()))
        return {"ok": False, "error": "意外错误：%s" % exc}
    return {"ok": True, **rep}


def api_lock(q) -> dict:
    """锁定当前位置：set=on/off/toggle；不带 set 只查当前页状态。"""
    from wps_layout import WpsError
    if wps_protect is None:
        return {"ok": False, "error": "保护工具没加载到（wps_protect.py 缺失）"}
    want = (q.get("set", [""])[0] or "").strip().lower()
    try:
        rep = _com(lambda: wps_protect.lock_set(want))
    except WpsError as exc:
        return {"ok": False, "error": str(exc)}
    except Exception as exc:                       # pragma: no cover
        _log("锁定位置异常：%r\n%s" % (exc, traceback.format_exc()))
        return {"ok": False, "error": "意外错误：%s" % exc}
    if rep.get("on"):
        _ensure_watchdog()
    return {"ok": True, **rep}


def api_settings(q) -> dict:
    if "gap" in q or "maxrow" in q or "toast" in q:
        cfg = _save_cfg({"gap_cm": q.get("gap", [None])[0],
                         "max_per_row": q.get("maxrow", [None])[0],
                         "toast_scale": q.get("toast", [None])[0]})
        _log("参数已保存：间距 %.2f cm，每行最多 %d 张，提示速度 ×%.2f"
             % (cfg["gap_cm"], cfg["max_per_row"], cfg["toast_scale"]))
    else:
        cfg = _cfg()
    return {"ok": True, "gap_cm": cfg["gap_cm"], "max_per_row": cfg["max_per_row"],
            "toast_scale": cfg["toast_scale"]}


def api_export(q) -> dict:
    """导出当前页 / 选中的页 / 指定页为一个独立的 .pptx。"""
    from wps_layout import WpsError
    if wps_export is None:
        return {"ok": False, "error": "导出模块没加载到（wps_export.py 缺失）"}
    mode = (q.get("mode", ["current"])[0] or "current").strip().lower()
    pages = (q.get("pages", [""])[0] or "").strip()
    open_folder = (q.get("open", ["1"])[0] or "1").strip().lower() not in (
        "0", "false", "no", "off")
    try:
        rep = _com(lambda: wps_export.run(mode=mode, pages=pages,
                                          open_folder=open_folder, log=_log))
    except WpsError as exc:
        _log("导出失败：%s" % str(exc).replace("\n", " "))
        return {"ok": False, "error": str(exc)}
    except Exception as exc:                       # pragma: no cover
        _log("导出异常：%r\n%s" % (exc, traceback.format_exc()))
        return {"ok": False, "error": "意外错误：%s" % exc}
    return {"ok": True, **rep}


def api_hello(q) -> dict:
    _STATE["addin_seen"] = time.time()
    _log("加载项已连上（nonce=%s）" % (q.get("nonce", ["-"])[0]))
    return {"ok": True, "service": SERVICE, "version": VERSION}


def api_line(q) -> dict:
    """画线模式开关。

    不带参数 -> 只查状态；带 set=on/off/toggle -> 真的开关。
    WPS 功能区那个按钮就是打这里，所以钩子装在**本服务进程**里：
    桥一直活着，关掉 WPS 再打开也还生效。
    """
    if line_mode is None:
        return {"ok": False, "on": False,
                "error": "画线模式的组件没加载到（line_mode.py 缺失）"}
    want = (q.get("set", [""])[0] or "").strip().lower()
    if want in ("1", "true", "yes"):
        want = "on"
    elif want in ("0", "false", "no"):
        want = "off"
    on = line_mode.running()
    if want == "toggle":
        want = "off" if on else "on"

    try:
        if want == "on" and not on:
            ok, msg = line_mode.start()
            if not ok:
                _log("画线模式开启失败：%s" % msg)
                return {"ok": False, "on": line_mode.running(), "error": msg}
            _log("画线模式已开启（WPS 功能区）")
        elif want == "off" and on:
            line_mode.stop()
            _log("画线模式已关闭（WPS 功能区）")
    except Exception as exc:                      # pragma: no cover
        _log("画线模式接口出错：%r" % exc)
        return {"ok": False, "on": False, "error": "画线模式出错：%s" % exc}

    running = line_mode.running()
    info = line_mode.info() if hasattr(line_mode, "info") else {}
    return {"ok": True, "on": running,
            "msg": ("已开启" if running else "已关闭") + (
                "" if (not running or info.get("ready") or not info) else
                "（没连上 WPS 演示，滚轮保持原样）"),
            **info}


ROUTES = {
    "/api/health": api_health,
    "/api/ping": api_ping,
    "/api/layout": api_layout,
    "/api/undo": api_undo,
    "/api/size": api_size,
    "/api/snapshot": api_snapshot,
    "/api/lock": api_lock,
    "/api/export": api_export,
    "/api/settings": api_settings,
    "/api/hello": api_hello,
    "/api/line": api_line,
}

# 127.0.0.1 / localhost 之外的来源一律不认（加载项页面可能就是本机 http 端口）
_LOCAL_HOSTS = ("127.0.0.1", "localhost", "::1", "[::1]")


# ---------------------------------------------------------------- server

class Handler(BaseHTTPRequestHandler):
    server_version = "MLToolsBridge/" + VERSION

    # ------------------------------------------------------------ 来源检查
    def _origin_ok(self) -> bool:
        """挡住网页里的跨站调用。

        WPS 的加载项页面是 file://，我们第一版连 ``Sec-Fetch-Site: cross-site``
        一起挡，结果把 WPS 自己的请求也拦了（file:// 页面对 127.0.0.1 的请求
        在 Chromium 眼里就是 cross-site）。所以现在只认**明确的外部来源**：

          * Origin 是 file:// / null / 空 / 本机 http(s)  -> 放行
          * Referer 是 file:// / null / 空 / 本机 http(s) -> 放行
          * 其它一律 403（网页 fetch、表单 POST、<img src> 都会带这两个之一）

        ``Sec-Fetch-Site`` 不再单独作为判据。注意：这挡的是浏览器，挡不住
        本机恶意程序（本地 HTTP 没有安全边界）。
        """
        def local(header: str) -> bool:
            if not header:
                return True
            low = header.strip().lower()
            if low in ("null", "file://", "file:"):
                return True
            if low.startswith("file:"):
                return True
            try:
                u = urlparse(header)
            except ValueError:
                return False
            if u.scheme not in ("http", "https"):
                return False
            return (u.hostname or "").lower() in _LOCAL_HOSTS

        origin = (self.headers.get("Origin") or "").strip()
        referer = (self.headers.get("Referer") or "").strip()
        return local(origin) and local(referer)

    def _send(self, payload: dict, code: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self) -> None:            # noqa: N802 - BaseHTTPRequestHandler
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self) -> None:                # noqa: N802
        self._route()

    def do_POST(self) -> None:               # noqa: N802
        self._route()

    def _route(self) -> None:
        if not self._origin_ok():
            _log("拒绝了跨站请求：%s  Origin=%r Referer=%r Sec-Fetch-Site=%r" % (
                self.path,
                self.headers.get("Origin"), self.headers.get("Referer"),
                self.headers.get("Sec-Fetch-Site")))
            self._send({"ok": False, "error": "只接受本机加载项的请求"}, 403)
            return

        parsed = urlparse(self.path)
        path = parsed.path.rstrip("/") or "/"

        if path in ("/", "/index.html"):
            self._send({"ok": True, "service": SERVICE,
                        "version": VERSION, "endpoints": sorted(ROUTES)})
            return

        fn = ROUTES.get(path)
        if fn is None:
            self._send({"ok": False, "error": "未知接口：%s" % path}, 404)
            return
        try:
            self._send(fn(parse_qs(parsed.query)))
        except Exception as exc:             # pragma: no cover
            _log("接口 %s 出错：%s\n%s" % (path, exc, traceback.format_exc()))
            self._send({"ok": False, "error": "服务端错误：%s" % exc}, 500)

    def log_message(self, fmt, *args) -> None:
        pass                                  # keep the console quiet


def _port_free(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            s.bind(("127.0.0.1", port))
            return True
        except OSError:
            return False


def _port_owner(port: int) -> str:
    """端口上是谁：'ours' / 'other' / ''（没人）。"""
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open("http://127.0.0.1:%d/api/health" % port, timeout=1.5) as r:
            data = json.loads(r.read().decode("utf-8", "replace"))
        return "ours" if data.get("service") == SERVICE else "other"
    except Exception:
        return "other"


def main() -> int:
    port = PORT
    for arg in sys.argv[1:]:
        if arg.isdigit():
            port = int(arg)

    if not _port_free(port):
        owner = _port_owner(port)
        if owner == "ours":
            _log("端口 %d 上已经跑着本服务，不用再起一份。" % port)
            return 0
        _log("端口 %d 被别的程序占用了（不是本插件）。"
             "把那个程序关掉，或者在命令行换个端口启动。" % port)
        return 1

    os.chdir(ROOT)
    sys.path.insert(0, str(ROOT))
    srv = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    srv.daemon_threads = True
    _log("桥已启动 http://127.0.0.1:%d  版本 %s  项目目录 %s" % (port, VERSION, ROOT))
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
