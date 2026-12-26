# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller onefile spec for the MWL工具 installation wizard.

Bundles build_pkg/dist/MLTools (the portable payload, already assembled by
build_portable.py) into installer_gui.py and produces a single .exe.
Run via build_installer.py.
"""
from pathlib import Path

ROOT = Path(SPECPATH)
APP = ROOT / 'build_pkg' / 'dist' / 'MLTools'
if not (APP / 'MLTools.exe').exists():
    raise SystemExit('missing payload: run build_portable.py first (%s)' % APP)

datas = [(str(APP), 'payload')]

EXCLUDES = [
    'PyQt6', 'PyQt5', 'PySide2', 'PySide6', 'numpy', 'matplotlib', 'scipy', 'pandas',
    'PIL', 'pptx', 'lxml', 'win32com', 'pythoncom', 'pywintypes', 'IPython',
    'pytest', 'setuptools', 'pip', 'sqlite3', 'unittest', 'pydoc_data', 'lib2to3',
]

a = Analysis(
    ['installer_gui.py'],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=['install_addin'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='MLTools-Setup',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    concat=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
