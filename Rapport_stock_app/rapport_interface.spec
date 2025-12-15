# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['rapport_interface.py'],
    pathex=[],
    binaries=[],
    datas=[('1 data_base data', '1 data_base data'), ('2 stock data', '2 stock data'), ('3 project date data', '3 project date data'), ('pictures', 'pictures')],
    hiddenimports=[],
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
    name='rapport_interface',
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
    icon=['pictures\\app_icon.ico'],
)
