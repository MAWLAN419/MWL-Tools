# -*- coding: utf-8 -*-
"""Install / uninstall the MWL工具 ribbon add-in for WPS 演示.

WPS reads local JS add-ins from::

    %APPDATA%\\kingsoft\\wps\\jsaddons\\
        publish.xml            <- manifest listing every add-in
        photo_wall_1.0.0\\      <- the add-in itself (index.html, main.js, ...)

That layout is what `wpsjs publish` produces, so no `wpsjs` / node is needed
here.  Nothing outside the user profile is touched, no admin rights required.

    py -3.12 install_addin.py                # 安装 + 开机自启 + 立刻启动后台
    py -3.12 install_addin.py --no-autostart # 只安装，不自启
    py -3.12 install_addin.py --uninstall    # 全部撤掉
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import time
import urllib.request
from pathlib import Path
from xml.etree import ElementTree as ET

from pw_version import SERVICE, VERSION

FROZEN = bool(getattr(sys, "frozen", False))
ROOT = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent
ADDIN_SRC = ROOT / "wps_addin"
BRIDGE = ROOT / "wps_bridge.py"

NAME = "photo_wall"
TYPE = "wpp"                      # 演示
FOLDER = "%s_%s" % (NAME, VERSION)

ADDONS = Path.home() / "AppData" / "Roaming" / "kingsoft" / "wps" / "jsaddons"
MANIFEST = ADDONS / "publish.xml"
# WPS 自己写的授权/启用记录：里面存着每个加载项的 md5 和 enable。
# 文件一改 md5 就对不上，WPS 会把 enable 置 false 直接不加载（功能区整个消失）。
AUTH = ADDONS / "authaddin.json"
STARTUP = (Path.home() / "AppData" / "Roaming" / "Microsoft" / "Windows"
           / "Start Menu" / "Programs" / "Startup")
VBS = STARTUP / "photo_wall_bridge.vbs"
PORT = 8619


# --------------------------------------------------------------------- utils

def pythonw() -> Path:
    exe = Path(sys.executable)
    w = exe.with_name("pythonw.exe")
    return w if w.exists() else exe


def health(timeout: float = 1.5):
    """GET /api/health -> dict, or None when nothing answers."""
    # 环境里配了 HTTP_PROXY 时，urllib 会把 127.0.0.1 也丢给代理 -> 502
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open("http://127.0.0.1:%d/api/health" % PORT,
                         timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8", "replace"))
    except Exception:
        return None


def bridge_alive(timeout: float = 1.5) -> bool:
    """端口上跑的是**我们**的服务，而不是别的程序。

    只看 "HTTP 200" 会被骗：8619 上换成任何别的服务，安装器都会以为
    后台已经起来了，用户的按钮却一直报错。
    """
    data = health(timeout)
    return bool(data and data.get("service") == SERVICE)


def bridge_cmd() -> list:
    """How to launch the bridge: bundled exe, or pythonw + script.

    frozen 时用 ``sys.executable``，不写死 "MLTools-WPS.exe"：打包版的 exe
    名字会随构建改（现存的一份 dist 里就叫 PhotoWall-WPS.exe），写死的话
    只能退回 pythonw + 脚本，而便携机上根本没有 Python。
    """
    if FROZEN:
        return [str(Path(sys.executable)), "--serve"]
    return [str(pythonw()), str(BRIDGE)]


def start_bridge(restart: bool = False) -> bool:
    """restart=True 时先把旧进程杀掉再起。

    更新过 line_mode.py 之后必须重启 —— 后台服务把模块 import 进去了，
    只换文件不重启，跑的还是旧逻辑（这正是"改了没生效"的经典来源）。
    """
    if restart:
        kill_bridge()
        time.sleep(0.6)
    if bridge_alive():
        return True
    other = health(1.0)
    if other is not None:
        # 端口上有个 HTTP 服务，但不是本插件：再起也是白起，说清楚
        print("  ! 8619 端口被别的程序占了（service=%r），后台服务起不来"
              % (other.get("service") or other))
        return False
    subprocess.Popen(bridge_cmd(), cwd=str(ROOT),
                     creationflags=0x00000008 | 0x08000000,   # DETACHED | NO_WINDOW
                     close_fds=True)
    for _ in range(30):
        time.sleep(0.2)
        if bridge_alive(0.5):
            return True
    return False


def read_manifest() -> ET.Element:
    if MANIFEST.exists():
        try:
            return ET.parse(str(MANIFEST)).getroot()
        except ET.ParseError:
            print("  ! 现有 publish.xml 解析失败，将重建（其他加载项可能受影响）")
    return ET.Element("jsplugins")


def entry(parent: ET.Element) -> ET.Element:
    node = ET.SubElement(parent, "jsplugin")
    node.set("name", NAME)
    node.set("type", TYPE)
    node.set("url", FOLDER)
    node.set("version", VERSION)
    node.set("enable", "enable_dev")
    node.set("install", "null")
    node.set("customDomain", "")
    return node


def write_manifest(root: ET.Element) -> None:
    ADDONS.mkdir(parents=True, exist_ok=True)
    ET.indent(root, space="    ")
    xml = ET.tostring(root, encoding="unicode")
    MANIFEST.write_text('<?xml version="1.0" encoding="UTF-8"?>\n' + xml + "\n",
                        encoding="utf-8")


def write_vbs() -> None:
    """Startup entry: launch the bridge windowless at every logon."""
    STARTUP.mkdir(parents=True, exist_ok=True)
    # VBScript quotes: "" inside a "..." literal is one literal quote.
    arg_expr = " ".join('""%s""' % c for c in bridge_cmd())
    body = (
        'Set sh = CreateObject("WScript.Shell")\r\n'
        'sh.CurrentDirectory = "%s"\r\n'
        'sh.Run "%s", 0, False\r\n' % (ROOT, arg_expr)
    )
    # WSH 认带 BOM 的 UTF-16LE，路径里有中文也不会乱码
    VBS.write_text(body, encoding="utf-16")


# --------------------------------------------------------------------- 安装

def purge_old_folders(keep: Path) -> int:
    """保留旧版本目录，不再删除。

    1.7.2 起：升级时 WPS 可能还没重启，旧页面（已加载的旧 main.js）仍以旧文件夹的 URL
    加载 images/*.svg；旧目录一删，InvalidateControl 触发 GetImage 后图标就 404 变空白
    （用户说的“图标有时候会消失”）。旧版本目录很小，全留着当兜底，
    publish.xml 仍然只指向新版本 (keep)。
    """
    print("  保留旧版本目录（升级后未重启 WPS 时旧页面仍能加载图标）")
    return 0


def reset_auth() -> None:
    """把本加载项从 WPS 的「禁用」名单里放出来。

    改过 ribbon.xml / main.js 之后 md5 变了，WPS 会把 enable 写成 false，
    结果是：JS 照样加载，但功能区那个选项卡直接不出现。
    这里删掉对应条目，让 WPS 重新校验并生成。
    """
    if not AUTH.exists():
        return
    import json
    try:
        data = json.loads(AUTH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        print("  ! authaddin.json 解析失败，跳过")
        return
    hit = False
    for host, block in list(data.items()):
        if not isinstance(block, dict):
            continue
        keys = [k for k, v in block.items()
                if isinstance(v, dict) and v.get("name") == NAME]
        # 别人的加载项：只有本机没有别的加载项时，清 namelist 才安全
        others = [k for k, v in block.items()
                  if k != "namelist" and isinstance(v, dict)
                  and v.get("name") != NAME]
        for k in keys:
            print("  解除禁用 -> %s (enable=%s)" % (NAME, block[k].get("enable")))
            block.pop(k, None)
            hit = True
        if "namelist" in block and keys and not others:
            # namelist 是 key 的密文串，解不开；只有在"这台机器上没有别的
            # 加载项"时才敢清空。否则清了会连带影响同事/客户机器上别的插件。
            block["namelist"] = ""
        elif others:
            print("  注意：这台机器上还有 %d 个别的 WPS 加载项，namelist 保持不动"
                  % len(others))
    if not hit:
        return
    backup = AUTH.with_suffix(".json.bak")
    try:
        backup.write_text(AUTH.read_text(encoding="utf-8"), encoding="utf-8")
    except OSError:
        pass
    AUTH.write_text(json.dumps(data, ensure_ascii=False, indent=4),
                    encoding="utf-8")


def install(autostart: bool) -> int:
    if not ADDIN_SRC.is_dir():
        print("找不到 wps_addin 目录：%s" % ADDIN_SRC)
        return 2

    ADDONS.mkdir(parents=True, exist_ok=True)
    target = ADDONS / FOLDER
    if target.exists():
        # WPS 可能还占着 index.html / main.js（刚关窗口、缓存还没放），
        # 删不掉就让它留着：copytree 会覆盖同名文件，别因为这一步整个安装失败
        shutil.rmtree(target, ignore_errors=True)
    try:
        shutil.copytree(ADDIN_SRC, target, dirs_exist_ok=True)
    except OSError as exc:
        print("  ! 复制加载项失败：%r" % exc)
        print("    请完全退出 WPS（所有文档窗口 + 右下角托盘图标）后再运行一次。")
        return 2
    print("  加载项文件 -> %s" % target)
    purge_old_folders(target)
    reset_auth()

    root = read_manifest()
    for old in root.findall("jsplugin"):
        if old.get("name") == NAME:
            root.remove(old)
    entry(root)
    write_manifest(root)
    print("  清单      -> %s" % MANIFEST)

    if autostart:
        write_vbs()
        print("  开机自启  -> %s" % VBS)
    elif VBS.exists():
        VBS.unlink()
        print("  开机自启  -> 已移除")

    ok = start_bridge(restart=True)
    if ok:
        print("  后台服务  -> 已就绪 127.0.0.1:%d" % PORT)
    else:
        print("  后台服务  -> 启动失败，日志尾部：")
        log = ROOT / "wps_bridge.log"
        if log.exists():
            for line in log.read_text(encoding="utf-8").splitlines()[-6:]:
                print("      " + line)

    print("""
装好了（版本 %s）。

  1. 完全关掉 WPS —— 所有文档窗口 + 右下角托盘图标，都要退
  2. 重新打开任意 .pptx，功能区长出「MWL工具」选项卡：
       排版 [原地排版][撤销排版][统一大小]  |  保护 [本页快照][还原本页][锁定][解锁]
       导出 [导出本页][导出选中页]
       画线 [画线模式]  |  参数 [排版参数][使用说明]
  3. 画线模式：点一下按钮亮起=生效，再点一下=关闭
       滚轮=上下移动 / Ctrl+滚轮=原生粗调 / Shift+滚轮=左右平移（版式临时加 4 个边界桩防翻页）
      它靠后台服务干活：装的时候已经设成开机自启，平时不用管；
      万一服务没在跑，双击 start_wps_bridge.bat（便携版双击 MLTools-WPS.exe）再按一次按钮。

注意：排版不改、不保存你的文件，看着满意再自己 Ctrl+S。
""" % VERSION)
    return 0 if ok else 1


# ------------------------------------------------------------------- 卸载

def kill_bridge() -> None:
    """kill 掉后台服务进程，两种形态都要认。

    源码版是 `pythonw.exe wps_bridge.py`；打包版是 `<本 exe> --serve`。
    以前只匹配前者，于是便携版"重启服务"等于没重启 —— 用户在跑旧代码。
    """
    exe_name = Path(sys.executable).name
    ps = (
        "Get-CimInstance Win32_Process | Where-Object { "
        "(($_.Name -eq 'pythonw.exe' -or $_.Name -eq 'python.exe') "
        "  -and $_.CommandLine -like '*wps_bridge.py*') "
        "-or ($_.Name -eq '%s' -and $_.CommandLine -like '*--serve*') "
        "} | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"
    ) % exe_name
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       capture_output=True, timeout=20)
    except Exception:
        pass


def uninstall() -> int:
    for d in ADDONS.glob("%s_*" % NAME):
        if d.is_dir():
            shutil.rmtree(d, ignore_errors=True)
            print("  已删除 %s" % d.name)
    reset_auth()

    if MANIFEST.exists():
        root = read_manifest()
        removed = 0
        for old in root.findall("jsplugin"):
            if old.get("name") == NAME:
                root.remove(old)
                removed += 1
        if removed:
            if len(root.findall("jsplugin")):
                write_manifest(root)
                print("  已从 publish.xml 移除 %d 条" % removed)
            else:
                MANIFEST.unlink()
                print("  清单已空，删除 publish.xml")

    if VBS.exists():
        VBS.unlink()
        print("  已移除开机自启")

    kill_bridge()
    print("\n卸载完成。重启 WPS 后「MWL工具」选项卡消失。")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="MWL工具 WPS 加载项安装器")
    ap.add_argument("--uninstall", action="store_true", help="卸载")
    ap.add_argument("--start", action="store_true", help="只启动后台服务")
    ap.add_argument("--no-autostart", action="store_true", help="不设开机自启")
    args = ap.parse_args()

    if args.start:
        ok = start_bridge(restart=True)
        print("后台服务：%s" % ("已就绪 127.0.0.1:%d" % PORT if ok
                              else "启动失败，看 wps_bridge.log"))
        return 0 if ok else 1
    return uninstall() if args.uninstall else install(not args.no_autostart)


if __name__ == "__main__":
    sys.exit(main())
