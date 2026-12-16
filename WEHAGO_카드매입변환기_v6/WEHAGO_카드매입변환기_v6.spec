# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all, collect_submodules

key_datas, key_binaries, key_hidden = collect_all('keyring')
pandas_hidden = collect_submodules('pandas')

block_cipher = None

a = Analysis(
    ['WEHAGO_카드매입변환기_v6.py'],
    pathex=[],
    binaries=key_binaries,
    datas=key_datas,
    hiddenimports=key_hidden + pandas_hidden + [
        'openpyxl', 'xlrd', 'xlrd.compdoc', 'xlrd.book', 'xlrd.sheet', 'keyring.backends.Windows'
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['playwright', 'pytest'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='WEHAGO_카드매입변환기_v6',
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