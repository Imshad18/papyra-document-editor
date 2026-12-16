# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for Papyra.

Build with:  pyinstaller --noconfirm Papyra.spec
Produces dist/Papyra/Papyra.exe (one folder, fast to start).
"""
import os

block_cipher = None
here = os.path.abspath(os.getcwd())

a = Analysis(
    ["run_papyra.py"],
    pathex=[here],
    binaries=[],
    datas=[("assets/papyra.ico", "assets")],
    hiddenimports=[
        "openpyxl", "openpyxl.cell._writer", "docx", "xlrd", "lxml._elementpath",
        "PySide6.QtPrintSupport", "PySide6.QtCharts", "PySide6.QtSvg",
        "PySide6.QtPdf", "PySide6.QtPdfWidgets", "PySide6.QtNetwork",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter", "matplotlib", "numpy", "scipy", "pandas", "PIL",
        "PySide6.QtQml", "PySide6.QtQuick", "PySide6.QtQuick3D",
        "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets",
        "PySide6.Qt3DCore", "PySide6.QtMultimedia",
        "PySide6.QtBluetooth", "PySide6.QtPositioning", "PySide6.QtSql",
        "PySide6.QtTest", "PySide6.QtDesigner",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Papyra",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    icon="assets/papyra.ico",
    version="build_tools/version_info.txt",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="Papyra",
)
