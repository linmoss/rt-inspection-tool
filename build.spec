# -*- mode: python ; coding: utf-8 -*-
import sys
from pathlib import Path

BASE = Path(SPECPATH)

a = Analysis(
    ['app.py'],
    pathex=[str(BASE)],
    binaries=[],
    datas=[
        (str(BASE / 'templates'), 'templates'),
        (str(BASE / 'static'), 'static'),
        (str(BASE / 'assets'), 'assets'),
    ],
    hiddenimports=[
        'flask', 'openpyxl', 'win32com', 'win32com.client', 'pythoncom',
        'pywintypes', 'reportlab', 'reportlab.pdfbase.cidfonts',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'numpy', 'pandas', 'scipy'],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='RT探伤委托单生成工具',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,          # 无黑窗口
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)
