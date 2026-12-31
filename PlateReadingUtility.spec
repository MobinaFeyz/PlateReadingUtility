# -*- mode: python ; coding: utf-8 -*-

import os

merge_backend_dir = os.path.join(SPECPATH, 'Merge_missed_videos')

a = Analysis(
    ['PlateReadingUtility.py'],
    pathex=[merge_backend_dir],
    binaries=[],
    datas=[('fonts', 'fonts')],
    hiddenimports=['sync_and_merge', 'spatial_merge'],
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
    name='PlateReadingUtility',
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
