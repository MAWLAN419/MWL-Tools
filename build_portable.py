# -*- coding: utf-8 -*-
"""Build the portable MWL工具 package.

    py -3.12 build_portable.py

Produces:  build_pkg/dist/MLTools/          (the folder you hand to someone)
           release/MWL工具_v<VERSION>_便携版.zip

The package is self-contained: no Python, no PyQt6, no pip install.
"""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import time
import zipfile
from pathlib import Path

from pw_version import VERSION

ROOT = Path(__file__).resolve().parent
BASE = ROOT / "build_pkg"
DIST = BASE / "dist"
WORK = BASE / "build"
APP = DIST / "MLTools"

# files/dirs copied next to the exes (NOT inside _internal)
PAYLOAD_DIRS = ["assets", "wps_addin"]
PAYLOAD_FILES = ["config.json", "presets.json"]

README = u"""MWL工具 __VERSION__  便携版
================================================

一、WPS 插件（在 WPS 演示里原地排版和保护对象）
    1. 双击 MLTools-WPS.exe，按提示安装。
    2. 【完全退出 WPS】（连右下角托盘图标一起退），再打开任意 .pptx。
    3. WPS 演示功能区出现「MWL工具」选项卡：
        排版 [原地排版] [撤销排版] [统一大小]
        保护 [本页快照] [还原本页] [锁定] [解锁]
        导出 [导出本页] [导出选中页]
        画线 [画线模式]
        参数与帮助 [排版参数] [使用说明]

    排版好后请自己 Ctrl+S 保存；工具不会自动保存文档。
    导出：在「原文件所在文件夹\\导出\\」生成独立副本，原文件不会改。
    画线模式：滚轮上下，Shift+滚轮左右，Ctrl+滚轮原生缩放，中键/Alt+滚轮上下；
    切页自动回中，关闭自动清理临时边界图形。
    卸载：直接双击本目录的「卸载 WPS 插件.cmd」，按提示确认即可。
          也可以在 PowerShell 中运行 .\\MLTools-WPS.exe --uninstall

二、桌面程序（照片墙排版 + 导出 PPTX）
    双击 MLTools.exe
    1. 点「选择照片…」或「文件夹」，也可以把图片文件直接拖进窗口
    2. 点「开始排版」，窗口里出预览，可以切换候选方案
    3. 点「导出 PPTX」，或「复制到 PPT」直接贴进 WPS

三、注意
    - 整个文件夹可以随便搬，但不要只拷 exe，_internal 必须跟着
    - 需要 Windows 10 / 11 64 位
    - 从 WPS/Word 里 Ctrl+V 可能只粘成一整块合成位图（来源软件限制）；
      想保留每张原图，请在资源管理器选图片文件后复制，或用「选择照片…」
    - 排版、统一大小会在内存里修改当前页对象，但不会自动保存；建议先备份

四、目录
    MLTools.exe          桌面照片墙程序
    MLTools-WPS.exe      WPS 加载项安装/卸载，同时兼任本地后台服务
    卸载 WPS 插件.cmd    双击卸载 WPS 加载项（按提示确认）
    _internal\\           运行库，别删、别单独移动
    assets\\              界面用的小图标
    wps_addin\\           WPS 加载项本体
    config.json          排版参数
    presets.json         预设
    out\\                 桌面程序导出结果
""".replace("__VERSION__", VERSION)

# 便携版根目录里的图形化“卸载按钮”：双击打开，交互确认后调用
# MLTools-WPS.exe --uninstall。它只卸载 WPS 加载项/自启/后台服务，
# 不删除便携文件夹和用户文件；想彻底清理时由用户自行删除整个文件夹。
UNINSTALL_CMD = r"""@echo off
chcp 65001 >nul
title 卸载 MWL工具
setlocal
cd /d "%~dp0"

echo.
echo ============================================================
echo   MWL工具 - 卸载 WPS 插件
echo ============================================================
echo.
echo 将移除：
echo   - WPS 演示功能区里的「MWL工具」选项卡
echo   - 后台本地服务与开机自启项
echo.
echo 不会删除：你的 PPT 文件、桌面程序的 out 目录、当前文件夹。
echo.
choice /C YN /M "确定现在卸载吗"
if errorlevel 2 goto :cancel
if not exist "%~dp0MLTools-WPS.exe" goto :missing

"%~dp0MLTools-WPS.exe" --uninstall
if errorlevel 1 goto :failed

echo.
echo 卸载操作已完成。请完全退出 WPS 后重新打开。
echo 如果要连同这个便携包一起删除，关闭此窗口后删除整个文件夹即可。
echo.
pause
exit /b 0

:cancel
echo.
echo 已取消卸载。
pause
exit /b 0

:missing
echo.
echo [错误] 找不到同目录的 MLTools-WPS.exe，请确认整个文件夹已完整解压。
pause
exit /b 1

:failed
echo.
echo [警告] 卸载程序返回失败，请查看弹出窗口的说明，或重新运行本按钮。
pause
exit /b 1
"""


def _p(msg: str) -> None:
    print(msg, flush=True)


def clean() -> None:
    for p in (DIST, WORK):
        if p.exists():
            _p("  clean %s" % p)
            shutil.rmtree(p)
    BASE.mkdir(parents=True, exist_ok=True)


def build() -> None:
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
           "--distpath", str(DIST), "--workpath", str(WORK),
           "--log-level", "WARN",
           str(ROOT / "photo_wall.spec")]
    _p("  PyInstaller ...")
    t0 = time.time()
    proc = subprocess.run(cmd, cwd=str(ROOT))
    if proc.returncode != 0:
        raise SystemExit("PyInstaller failed (%d)" % proc.returncode)
    _p("  built in %.0f s" % (time.time() - t0))


def assemble() -> None:
    if not (APP / "MLTools.exe").exists():
        raise SystemExit("missing %s" % (APP / "MLTools.exe"))

    for d in PAYLOAD_DIRS:
        src = ROOT / d
        if src.is_dir():
            # dirs_exist_ok: 重跑 assemble 时不要炸（PyInstaller 已经建过这些目录）
            shutil.copytree(src, APP / d, dirs_exist_ok=True)
            _p("  + %s/" % d)

    for f in PAYLOAD_FILES:
        src = ROOT / f
        if src.exists():
            shutil.copy2(src, APP / f)
            _p("  + %s" % f)

    # Ship a config that does not point at the author's F:\ drive.
    cfg_path = APP / "config.json"
    if cfg_path.exists():
        cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
        cfg["source_dir"] = ""
        cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2),
                            encoding="utf-8")
        _p("  ~ config.json: source_dir cleared")

    (APP / "out").mkdir(exist_ok=True)
    (APP / "使用说明.txt").write_text(README, encoding="utf-8-sig")
    _p("  + 使用说明.txt")
    (APP / "卸载 WPS 插件.cmd").write_text(UNINSTALL_CMD, encoding="utf-8-sig", newline="\r\n")
    _p("  + 卸载 WPS 插件.cmd")


def make_zip() -> Path:
    out = ROOT / "release" / ("MWL工具_v%s_便携版.zip" % VERSION)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        out.unlink()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for p in APP.rglob("*"):
            z.write(p, Path("MLTools") / p.relative_to(APP))
    _p("  zip -> %s  (%.1f MB)" % (out, out.stat().st_size / 1048576.0))
    return out


def summary() -> None:
    total = sum(p.stat().st_size for p in APP.rglob("*") if p.is_file())
    n = sum(1 for p in APP.rglob("*") if p.is_file())
    _p("")
    _p("folder : %s" % APP)
    _p("files  : %d   size: %.1f MB" % (n, total / 1048576.0))
    for exe in ("MLTools.exe", "MLTools-WPS.exe"):
        p = APP / exe
        _p("  %-20s %.1f MB" % (exe, p.stat().st_size / 1048576.0))


if __name__ == "__main__":
    _p("[1/5] clean")
    clean()
    _p("[2/5] pyinstaller")
    build()
    _p("[3/5] assemble")
    assemble()
    _p("[4/5] zip")
    make_zip()
    _p("[5/5] summary")
    summary()
