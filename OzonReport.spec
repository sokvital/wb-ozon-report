# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['wb_ozon_report.py'],
    pathex=[],
    binaries=[],
    datas=[],
    # PDF-акт разбирается ленивым импортом, поэтому PyInstaller не видит
    # пакет автоматически. Явно включаем его в Windows-сборку.
    hiddenimports=['pypdf'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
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
    name='OzonReport',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
