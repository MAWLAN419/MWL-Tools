# -*- coding: utf-8 -*-
"""Build the single-file MWL工具 installation wizard (.exe).

    py -3.12 build_installer.py

Requires build_pkg/dist/MLTools to be current (run build_portable.py first).
Output: build_pkg/installer_dist/MLTools-Setup.exe
        release/MWL工具_v<VERSION>_安装向导.exe
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import time
from pathlib import Path

from pw_version import VERSION

ROOT = Path(__file__).resolve().parent
BASE = ROOT / "build_pkg"
DIST = BASE / "installer_dist"
WORK = BASE / "installer_build"
APP = BASE / "dist" / "MLTools"


def main() -> int:
    if not (APP / "MLTools.exe").exists():
        raise SystemExit("缺少 build_pkg/dist/MLTools，先运行 build_portable.py")
    for p in (DIST, WORK):
        if p.exists():
            shutil.rmtree(p, ignore_errors=True)
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
           "--distpath", str(DIST), "--workpath", str(WORK),
           "--log-level", "WARN", str(ROOT / "installer.spec")]
    t0 = time.time()
    print("PyInstaller installer …", flush=True)
    r = subprocess.run(cmd, cwd=str(ROOT))
    if r.returncode != 0:
        raise SystemExit("PyInstaller failed: %d" % r.returncode)
    built = DIST / "MLTools-Setup.exe"
    if not built.exists():
        raise SystemExit("missing built exe: %s" % built)
    out = ROOT / "release" / ("MWL工具_v%s_安装向导.exe" % VERSION)
    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(built, out)
    print("installer ->", out, "%.1f MB" % (out.stat().st_size / 1048576.0), "(%.0fs)" % (time.time() - t0))
    return 0


if __name__ == "__main__":
    sys.exit(main())
