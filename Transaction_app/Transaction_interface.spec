# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['Transaction_interface.py'],
    pathex=[],
    binaries=[],
    datas=[('1 Gamme data', '1 Gamme data'), ('2 BackFlush data', '2 BackFlush data'), ('3 Transaction data', '3 Transaction data'), ('4 Cost data', '4 Cost data'), ('pictures', 'pictures')],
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
    name='Transaction_interface',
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
