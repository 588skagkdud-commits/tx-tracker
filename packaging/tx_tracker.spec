# -*- mode: python ; coding: utf-8 -*-
import os
import sys
from PyInstaller.utils.hooks import collect_submodules

ROOT_DIR = os.path.abspath(os.path.join(SPECPATH, ".."))
SRC_DIR = os.path.join(ROOT_DIR, "src")
if SRC_DIR not in sys.path:
    sys.path.insert(0, SRC_DIR)

hidden = (
    collect_submodules("tx_tracker")
    + collect_submodules("keyring")
    + collect_submodules("msoffcrypto")
    + ["xlrd", "openpyxl", "olefile", "sqlite3"]
)
if sys.platform == "win32":
    hidden += collect_submodules("win32ctypes")

a = Analysis(
    [os.path.join(ROOT_DIR, "launcher.py")],
    pathex=[SRC_DIR],
    binaries=[],
    datas=[],
    hiddenimports=hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest", "tkinter", "matplotlib", "numpy", "pandas"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="거래추적기",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
