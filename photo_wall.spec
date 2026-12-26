# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec: one portable folder, two executables.

    MLTools.exe         desktop window (PyQt6)
    MLTools-WPS.exe     WPS ribbon installer + local bridge service

Both share a single _internal folder, so the package is about the size of
one app instead of two.
"""
from PyInstaller.utils.hooks import collect_data_files

# python-pptx ships default.pptx / template parts as package data; without
# this Presentation() fails at runtime with a missing-template error.
pptx_datas = collect_data_files('pptx')

EXCLUDES = [
    'tkinter', 'numpy', 'matplotlib', 'scipy', 'pandas', 'IPython',
    'PyQt5', 'PySide2', 'PySide6', 'pytest', 'setuptools', 'pip',
    'sqlite3', 'unittest', 'pydoc_data', 'lib2to3',
]

a_gui = Analysis(
    ['gui_app.py'],
    pathex=[],
    binaries=[],
    datas=pptx_datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=0,
)

a_wps = Analysis(
    ['wps_installer.py'],
    pathex=[],
    binaries=[],
    datas=[],
    # 画线模式由桥在运行时 import，静态分析有时会漏，显式带上
    hiddenimports=['line_mode'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    noarchive=False,
    optimize=0,
)

pyz_gui = PYZ(a_gui.pure)
pyz_wps = PYZ(a_wps.pure)

exe_gui = EXE(
    pyz_gui,
    a_gui.scripts,
    [],
    exclude_binaries=True,
    name='MLTools',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

exe_wps = EXE(
    pyz_wps,
    a_wps.scripts,
    [],
    exclude_binaries=True,
    name='MLTools-WPS',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe_gui,
    a_gui.binaries,
    a_gui.datas,
    exe_wps,
    a_wps.binaries,
    a_wps.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='MLTools',
)
