# -*- coding: utf-8 -*-
"""MWL工具 安装向导（Windows，tkinter）。

单文件安装器（由 installer.spec 用 PyInstaller 打成 onefile）：
  * 欢迎页 → 选择主程序安装位置（默认 %LOCALAPPDATA%\\MLTools）→ 安装进度 → 完成页
  * 解压内置 payload 到所选目录
  * 写 WPS 插件到 %APPDATA%\\kingsoft\\wps\\jsaddons（WPS 规定的位置，用户不能选）
  * 写开机自启（指向所选目录的 MLTools-WPS.exe --serve）
  * 创建桌面/开始菜单快捷方式
  * 写 HKCU 卸载项 + 目录内「卸载 MWL工具.cmd」

无人值守（测试/静默安装）：
  installer_gui.exe --silent <目标目录> [--no-shortcuts] [--log <日志文件>]
"""
from __future__ import annotations

import base64
import contextlib
import io
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
import traceback
from pathlib import Path

APP_TITLE = "MWL工具"
try:
    from pw_version import VERSION
except Exception:
    VERSION = "1.7.0"

FROZEN = bool(getattr(sys, "frozen", False))
# onefile 的临时解压目录；开发时就在本文件旁边
BASE = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
PAYLOAD = BASE / "payload"
if not PAYLOAD.is_dir() and (BASE / "build_pkg" / "dist" / "MLTools").is_dir():
    PAYLOAD = BASE / "build_pkg" / "dist" / "MLTools"   # dev run from the repo
DEFAULT_DIR = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / "AppData" / "Local")) / "MLTools"
NO_WINDOW = 0x08000000


def _ps(command: str, timeout: int = 60):
    """Run a PowerShell script (UTF-16 base64 -> no quoting hell)."""
    enc = base64.b64encode(command.encode("utf-16le")).decode("ascii")
    return subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc],
        capture_output=True, timeout=timeout, creationflags=NO_WINDOW,
    )


def _q(s: str) -> str:
    return str(s).replace("'", "''")


def make_shortcuts(dest: Path, desktop: bool = True, startmenu: bool = True) -> None:
    lines = []
    if desktop:
        lines.append(
            "$d=[Environment]::GetFolderPath('Desktop'); "
            "$w=New-Object -ComObject WScript.Shell; "
            "$s=$w.CreateShortcut((Join-Path $d 'MWL工具.lnk')); "
            "$s.TargetPath='%s'; $s.WorkingDirectory='%s'; $s.Description='MWL工具'; $s.Save()"
            % (_q(dest / "MLTools.exe"), _q(dest))
        )
    if startmenu:
        lines.append(
            "$p=[Environment]::GetFolderPath('Programs'); "
            "$dir=Join-Path $p 'MWL工具'; New-Item -ItemType Directory -Force -Path $dir | Out-Null; "
            "$w=New-Object -ComObject WScript.Shell; "
            "$s=$w.CreateShortcut((Join-Path $dir 'MWL工具.lnk')); "
            "$s.TargetPath='%s'; $s.WorkingDirectory='%s'; $s.Description='MWL工具'; $s.Save(); "
            "$u=$w.CreateShortcut((Join-Path $dir '卸载 MWL工具.lnk')); "
            "$u.TargetPath='%s'; $u.WorkingDirectory='%s'; $u.Description='卸载 MWL工具'; $u.Save()"
            % (_q(dest / "MLTools.exe"), _q(dest), _q(dest / "卸载 MWL工具.cmd"), _q(dest))
        )
    if lines:
        # 改名后的第一次安装：把旧名字「ML 工具」的快捷方式/开始菜单目录清掉，免得桌面留着两份。
        lines.append(
            "$d=[Environment]::GetFolderPath('Desktop'); "
            "Remove-Item -LiteralPath (Join-Path $d 'ML 工具.lnk') -ErrorAction SilentlyContinue; "
            "$p=[Environment]::GetFolderPath('Programs'); "
            "Remove-Item -LiteralPath (Join-Path $p 'ML 工具') -Recurse -ErrorAction SilentlyContinue"
        )
        r = _ps("\n".join(lines))
        if r.returncode != 0:
            raise RuntimeError("创建快捷方式失败: " + (r.stderr or b"").decode("gbk", "replace")[:400])


def write_uninstaller(dest: Path) -> None:
    """目录里的卸载脚本：移除 WPS 插件/自启动/注册表，再延迟删除程序目录。"""
    body = (
        "@echo off\r\n"
        "chcp 65001 >nul\r\n"
        "setlocal\r\n"
        'set "DIR=%~dp0"\r\n'
        "echo.\r\n"
        "echo 正在卸载 MWL工具的 WPS 插件 / 开机自启...\r\n"
        '"%DIR%MLTools-WPS.exe" --uninstall\r\n'
        'reg delete "HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\MLTools" /f >nul 2>nul\r\n'
        "powershell -NoProfile -ExecutionPolicy Bypass -Command \"Remove-Item -LiteralPath "
        "(Join-Path $env:USERPROFILE 'Desktop\\MWL工具.lnk') -ErrorAction SilentlyContinue; "
        "Remove-Item -LiteralPath (Join-Path $env:APPDATA 'Microsoft\\Windows\\Start Menu\\Programs\\MWL工具') "
        "-Recurse -ErrorAction SilentlyContinue\"\r\n"
        "cd /d \"%TEMP%\"\r\n"
        "echo.\r\n"
        "echo 已移除 WPS 插件。正在删除程序文件（约 2 秒后自动完成）...\r\n"
        "start \"\" /min powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command "
        "\"Start-Sleep -Seconds 2; Remove-Item -LiteralPath '%DIR%' -Recurse -Force -ErrorAction SilentlyContinue\"\r\n"
        "exit /b 0\r\n"
    )
    (dest / "卸载 MWL工具.cmd").write_bytes(body.encode("utf-8-sig"))
    try:
        (dest / "卸载 ML 工具.cmd").unlink()
    except OSError:
        pass


def register_uninstall(dest: Path) -> None:
    try:
        import winreg
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                               r"Software\Microsoft\Windows\CurrentVersion\Uninstall\MLTools")
        winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, "MWL工具（MLTools）")
        winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, VERSION)
        winreg.SetValueEx(key, "Publisher", 0, winreg.REG_SZ, "MWL工具")
        winreg.SetValueEx(key, "InstallLocation", 0, winreg.REG_SZ, str(dest))
        winreg.SetValueEx(key, "DisplayIcon", 0, winreg.REG_SZ, str(dest / "MLTools.exe"))
        winreg.SetValueEx(key, "UninstallString", 0, winreg.REG_SZ, '"%s"' % (dest / "卸载 MWL工具.cmd"))
        winreg.SetValueEx(key, "NoModify", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(key, "NoRepair", 0, winreg.REG_DWORD, 1)
        winreg.CloseKey(key)
    except Exception:
        pass


def _copy_payload(dest: Path, log, progress) -> None:
    if not PAYLOAD.is_dir():
        raise RuntimeError("安装包缺少内置文件（payload）: %s" % PAYLOAD)
    files = [p for p in PAYLOAD.rglob("*") if p.is_file()]
    total = sum(p.stat().st_size for p in files) or 1
    done = 0
    log("正在复制程序文件到：%s" % dest)
    for i, src in enumerate(files):
        rel = src.relative_to(PAYLOAD)
        dst = dest / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        done += src.stat().st_size
        if i % 40 == 0 or i == len(files) - 1:
            progress(0.62 * done / total, "正在复制文件… %d / %d" % (i + 1, len(files)))
    log("程序文件复制完成（%d 个文件）。" % len(files))


def _kill_all_bridge() -> None:
    """停掉旧的桥：源码版(pythonw wps_bridge.py) + 所有 MLTools-WPS.exe --serve。
    安装器自身叫 MWL工具_安装向导.exe，install_addin.kill_bridge 默认按 sys.executable
    的名字去找，找不到 MLTools-WPS.exe —— 所以安装器要换成这个通吃的版本。"""
    ps = (
        "Get-CimInstance Win32_Process | Where-Object { "
        "(($_.Name -eq 'pythonw.exe' -or $_.Name -eq 'python.exe') -and $_.CommandLine -like '*wps_bridge.py*') "
        "-or ($_.Name -eq 'MLTools-WPS.exe' -and $_.CommandLine -like '*--serve*') "
        "} | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"
    )
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=20)
    except Exception:
        pass
    time.sleep(0.6)


def install_core(dest, desktop: bool = True, startmenu: bool = True,
                 log=print, progress=lambda frac, text: None) -> int:
    """Do the whole installation. Returns exit code (0 ok). Raises on unexpected errors."""
    dest = Path(dest).expanduser().resolve()
    if dest == dest.parent:
        raise RuntimeError("不能把程序直接装到磁盘根目录，请选择一个文件夹。")
    if dest.exists():
        if not dest.is_dir():
            raise RuntimeError("目标位置已存在同名文件，不是文件夹：%s" % dest)
        if any(dest.iterdir()) and not (dest / "MLTools.exe").exists():
            # GUI layer already confirmed; CLI/silent still be cautious
            log("目标目录非空（非旧版 MWL工具），继续写入 / 覆盖同名文件。")
    dest.mkdir(parents=True, exist_ok=True)

    progress(0.02, "准备安装…")
    # 覆盖安装时旧的后台服务（可能正从 dest 运行 MLTools-WPS.exe --serve）会锁住文件，
    # 先把它停掉再复制；安装完 ia.install(restart=True) 会用新位置重新拉起。
    _kill_all_bridge()
    _copy_payload(dest, log, progress)

    # --- WPS 插件 + 自启动 + 启动后台（复用正式安装逻辑，但把“程序根目录”指到用户选的位置）---
    import install_addin as ia
    ia.ROOT = dest
    ia.ADDIN_SRC = dest / "wps_addin"
    ia.BRIDGE = dest / "wps_bridge.py"
    ia.FROZEN = True
    ia.bridge_cmd = lambda: [str(dest / "MLTools-WPS.exe"), "--serve"]
    ia.kill_bridge = _kill_all_bridge

    progress(0.68, "正在安装 WPS 演示加载项…")
    buf = io.StringIO()
    try:
        with contextlib.redirect_stdout(buf):
            code = ia.install(True)
    finally:
        for line in buf.getvalue().splitlines():
            log(line)
    if code != 0:
        log("WPS 插件安装没有成功（返回 %s）。" % code)
        return int(code or 1)

    progress(0.86, "写入卸载入口 / 快捷方式…")
    write_uninstaller(dest)
    register_uninstall(dest)
    try:
        make_shortcuts(dest, desktop=desktop, startmenu=startmenu)
        log("快捷方式：桌面=%s，开始菜单=%s" % ("是" if desktop else "否", "是" if startmenu else "否"))
    except Exception as exc:
        log("警告：快捷方式创建失败（不影响主体功能）：%s" % exc)

    progress(1.0, "安装完成")
    log("安装完成：%s" % dest)
    return 0


def _silent(args):
    """installer.exe --silent <dir> [--no-shortcuts] [--log <file>]"""
    if not args or args[0].startswith("--"):
        print("usage: --silent <dest> [--no-shortcuts] [--log <file>]", file=sys.stderr)
        return 2
    dest = Path(args[0])
    no_short = "--no-shortcuts" in args
    logfile = None
    if "--log" in args:
        logfile = Path(args[args.index("--log") + 1])
    lines = []

    def log(s):
        lines.append(str(s))
        try:
            print(s)
        except Exception:
            pass

    code = 1
    try:
        code = install_core(dest, desktop=not no_short, startmenu=not no_short, log=log)
    except Exception:
        log(traceback.format_exc())
        code = 1
    if logfile:
        try:
            logfile.write_text("\n".join(lines) + "\n", encoding="utf-8")
        except Exception:
            pass
    return code


# ================================================================== GUI
def gui_main():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title("MWL工具 %s — 安装向导" % VERSION)
    root.geometry("640x470")
    root.minsize(620, 440)

    # fonts: prefer Microsoft YaHei UI
    try:
        import tkinter.font as tkfont
        fams = set(tkfont.families())
        for f in ("Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "Segoe UI"):
            if f in fams:
                root.option_add("*Font", (f, 10))
                break
    except Exception:
        pass

    style = ttk.Style()
    try:
        style.theme_use("vista")
    except Exception:
        pass

    topbar = tk.Frame(root, bg="#1f5fae", height=70)
    topbar.pack(fill="x")
    tk.Label(topbar, text="MWL工具 安装向导", bg="#1f5fae", fg="white",
             font=("Microsoft YaHei UI", 17, "bold"), anchor="w").pack(fill="x", padx=24, pady=(12, 0))
    tk.Label(topbar, text="版本 %s    ·    图片排版 / WPS 演示插件" % VERSION, bg="#1f5fae", fg="#dbe9ff",
             anchor="w").pack(fill="x", padx=26, pady=(0, 10))

    body = tk.Frame(root, padx=26, pady=16)
    body.pack(fill="both", expand=True)

    nav = tk.Frame(root, padx=26, pady=12)
    nav.pack(fill="x", side="bottom")

    state = {"page": "welcome", "dest": None, "desktop": tk.BooleanVar(value=True),
             "startmenu": tk.BooleanVar(value=True), "q": queue.Queue(), "busy": False}
    dirvar = tk.StringVar(value=str(DEFAULT_DIR))

    def clear_body():
        for w in body.winfo_children():
            w.destroy()
        for w in nav.winfo_children():
            w.destroy()

    def page_welcome():
        state["page"] = "welcome"
        clear_body()
        tk.Label(body, text="欢迎使用 MWL工具安装向导", font=("Microsoft YaHei UI", 16, "bold"),
                 anchor="w").pack(fill="x", pady=(12, 10))
        txt = (
            "本向导将把 MWL工具安装到你的电脑：\n\n"
            "  · 桌面端图片排版工具（MLTools.exe）\n"
            "  · WPS 演示插件「MWL工具」：原地排版、统一大小、本页快照/还原本页、锁定/解锁、\n"
            "    导出本页/选中页、画线模式\n\n"
            "你会选择主程序的安装位置；WPS 插件本体由 WPS 规定放在用户目录的 AppData 下。\n\n"
            "点击「下一步」继续。"
        )
        tk.Label(body, text=txt, justify="left", anchor="nw").pack(fill="both", expand=True)
        ttk.Button(nav, text="取消", command=root.destroy).pack(side="right")
        ttk.Button(nav, text="下一步 >", command=page_dir).pack(side="right", padx=8)

    def page_dir():
        state["page"] = "dir"
        clear_body()
        tk.Label(body, text="选择安装位置", font=("Microsoft YaHei UI", 16, "bold"), anchor="w").pack(fill="x", pady=(6, 10))
        tk.Label(body, text="将 MWL工具主程序安装到这个文件夹：", anchor="w").pack(fill="x")

        row = tk.Frame(body)
        row.pack(fill="x", pady=(5, 3))
        ent = ttk.Entry(row, textvariable=dirvar)
        ent.pack(side="left", fill="x", expand=True)

        def browse():
            d = filedialog.askdirectory(initialdir=str(Path(dirvar.get()).parent),
                                        title="选择安装位置", mustexist=False)
            if d:
                dirvar.set(str(Path(d) / "MLTools") if Path(d).name.lower() != "mltools" else d)

        ttk.Button(row, text="浏览…", command=browse).pack(side="left", padx=(8, 0))
        tk.Label(body, text="需要约 260 MB 可用空间。建议放在非系统盘或默认的用户目录（无需管理员权限）。",
                 fg="#666", anchor="w").pack(fill="x", pady=(2, 10))

        note = tk.Label(body, anchor="w", justify="left", bg="#f2f6fb", padx=10, pady=8,
                        text=("WPS 插件文件（约几十 KB）由 WPS 固定从用户 AppData 下的 jsaddons 目录读取，\n"
                              "这一份的位置不能改；向导会自动安装并写好设置，无需你操心。"))
        note.pack(fill="x", pady=(2, 8))
        ttk.Checkbutton(body, text="创建桌面快捷方式", variable=state["desktop"]).pack(anchor="w")
        ttk.Checkbutton(body, text="创建开始菜单快捷方式（含卸载入口）", variable=state["startmenu"]).pack(anchor="w", pady=(3, 0))

        ttk.Button(nav, text="< 上一步", command=page_welcome).pack(side="left")
        ttk.Button(nav, text="安装", command=start_install).pack(side="right", padx=8)
        ttk.Button(nav, text="取消", command=root.destroy).pack(side="right")

    def start_install():
        raw = dirvar.get().strip().strip('"')
        if not raw:
            messagebox.showwarning("安装位置", "请填写安装位置。")
            return
        try:
            dest = Path(raw).expanduser().resolve()
        except Exception as e:
            messagebox.showwarning("安装位置", "路径无效：%s" % e)
            return
        if dest == dest.parent:
            messagebox.showwarning("安装位置", "不能装到磁盘根目录，请选择一个文件夹。")
            return
        if dest.exists() and any(dest.iterdir()) and not (dest / "MLTools.exe").exists():
            if not messagebox.askyesno("目录非空", "目录\n%s\n\n已存在其它文件。继续会向其中写入/覆盖同名文件，是否继续？" % dest):
                return
        if dest.exists() and (dest / "MLTools.exe").exists():
            if not messagebox.askyesno("覆盖安装", "目录 %s 里已有 MWL工具。\n继续将覆盖安装，保留原有的 out 等文件。是否继续？" % dest):
                return
        state["dest"] = dest
        page_progress()
        t = threading.Thread(target=worker, args=(dest, bool(state["desktop"].get()), bool(state["startmenu"].get())), daemon=True)
        t.start()
        root.after(80, pump)

    def page_progress():
        state["page"] = "progress"
        state["busy"] = True
        clear_body()
        tk.Label(body, text="正在安装 MWL工具…", font=("Microsoft YaHei UI", 15, "bold"), anchor="w").pack(fill="x", pady=(10, 8))
        state["pvar"] = tk.DoubleVar(value=0.0)
        state["plabel"] = tk.StringVar(value="准备安装…")
        pb = ttk.Progressbar(body, variable=state["pvar"], maximum=100, length=520)
        pb.pack(fill="x", pady=(2, 4))
        tk.Label(body, textvariable=state["plabel"], anchor="w", fg="#333").pack(fill="x")
        state["logtext"] = tk.Text(body, height=10, width=70, state="disabled", wrap="word")
        state["logtext"].pack(fill="both", expand=True, pady=(8, 0))
        ttk.Button(nav, text="请稍候…", state="disabled").pack(side="right")

    def append_log(s):
        try:
            t = state.get("logtext")
            if t is None:
                return
            t.configure(state="normal")
            t.insert("end", str(s) + "\n")
            t.see("end")
            t.configure(state="disabled")
        except Exception:
            pass

    def worker(dest, desktop, startmenu):
        q = state["q"]
        try:
            code = install_core(dest, desktop=desktop, startmenu=startmenu,
                                log=lambda s: q.put(("log", s)),
                                progress=lambda frac, text: q.put(("prog", frac, text)))
            q.put(("done", code, dest))
        except Exception:
            q.put(("log", traceback.format_exc()))
            q.put(("done", 1, dest))

    def pump():
        q = state["q"]
        try:
            while True:
                msg = q.get_nowait()
                if msg[0] == "log":
                    append_log(msg[1])
                elif msg[0] == "prog":
                    try:
                        state["pvar"].set(float(msg[1]) * 100.0)
                        state["plabel"].set(str(msg[2]))
                    except Exception:
                        pass
                elif msg[0] == "done":
                    state["busy"] = False
                    show_done(msg[1], msg[2])
                    return
        except queue.Empty:
            pass
        root.after(80, pump)

    def show_done(code, dest):
        state["page"] = "done"
        clear_body()
        if code == 0:
            tk.Label(body, text="安装完成", font=("Microsoft YaHei UI", 16, "bold"), anchor="w",
                     fg="#1c7c34").pack(fill="x", pady=(10, 10))
            txt = (
                "MWL工具已安装到：\n%s\n\n"
                "· 桌面 / 开始菜单已有「MWL工具」快捷方式\n"
                "· WPS 演示插件已安装到用户 AppData（由 WPS 规定的位置）\n"
                "· 后台服务已启动，并已设为开机自启\n\n"
                "现在重新打开 WPS 演示任意 .pptx，顶部会出现「MWL工具」选项卡。\n"
                "第一次加载若提示「是否信任」，点确定即可。\n"
                "· 卸载：开始菜单 → MWL工具 → 卸载 MWL工具；或设置 → 应用里找 MWL工具。"
            ) % dest
            tk.Label(body, text=txt, justify="left", anchor="nw").pack(fill="both", expand=True)
            ttk.Button(nav, text="启动 MWL工具", command=lambda: launch(dest)).pack(side="left")
            ttk.Button(nav, text="完成", command=root.destroy).pack(side="right")
        else:
            tk.Label(body, text="安装没有完成", font=("Microsoft YaHei UI", 16, "bold"), anchor="w",
                     fg="#b03a2e").pack(fill="x", pady=(10, 10))
            tk.Label(body, text="请查看上面的日志；常见原因：WPS 正在占用文件、目标目录没有写入权限。\n"
                               "也可以换一个安装位置后重试。", justify="left", anchor="w").pack(fill="x")
            logtxt = state.get("logtext")
            ttk.Button(nav, text="上一步", command=page_dir).pack(side="left")
            ttk.Button(nav, text="关闭", command=root.destroy).pack(side="right")

    def launch(dest):
        try:
            subprocess.Popen([str(dest / "MLTools.exe")], cwd=str(dest))
        except Exception as e:
            messagebox.showwarning("启动失败", str(e))

    page_welcome()
    root.mainloop()
    return 0


def main():
    args = sys.argv[1:]
    if "--silent" in args:
        i = args.index("--silent")
        return _silent(args[i + 1:])
    if "--version" in args:
        return 0
    return gui_main()


if __name__ == "__main__":
    sys.exit(main())
