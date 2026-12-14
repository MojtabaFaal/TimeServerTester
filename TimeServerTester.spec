# -*- mode: python ; coding: utf-8 -*-
# One-file, windowed Windows build. User settings and logs are created beside the EXE.
from PyInstaller.utils.hooks import collect_submodules, collect_data_files, collect_dynamic_libs

tray_hiddenimports = (
    collect_submodules("pystray") + collect_submodules("docx") + collect_submodules("yaml")
    + collect_submodules("windows_toasts") + collect_submodules("winrt")
) + [
    "PIL.Image", "PIL.ImageDraw", "PIL.ImageFont", "internet_connectivity",
    "openpyxl.drawing.image", "reportlab.pdfbase.ttfonts", "reportlab.platypus",
    "arabic_reshaper", "bidi.algorithm", "tomli_w",
]
toast_binaries = collect_dynamic_libs("winrt")
toast_datas = collect_data_files("windows_toasts")

analysis = Analysis(
    ["TimeServerTester.py"],
    pathex=["."],
    binaries=toast_binaries,
    datas=[("timeserver.ico", "."), ("error_messages.json", "."), ("internet_check_urls.json", "."), ("flags", "flags"), ("THIRD_PARTY_NOTICES.txt", ".")] + toast_datas,
    hiddenimports=tray_hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(analysis.pure)

exe = EXE(
    pyz,
    analysis.scripts,
    analysis.binaries,
    analysis.datas,
    [],
    name="TimeServerTester",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon="timeserver.ico",
    version="version_info.txt",
)
