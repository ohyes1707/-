# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

keyring_datas, keyring_binaries, keyring_hidden = collect_all('keyring')
pandas_datas, pandas_binaries, pandas_hidden = collect_all('pandas')
openpyxl_datas, openpyxl_binaries, openpyxl_hidden = collect_all('openpyxl')
xlrd_datas, xlrd_binaries, xlrd_hidden = collect_all('xlrd')

block_cipher = None

a = Analysis(
    ['WEHAGO_카드매입변환기_v5.py'],
    pathex=[],
    binaries=keyring_binaries + pandas_binaries + openpyxl_binaries + xlrd_binaries,
    datas=keyring_datas + pandas_datas + openpyxl_datas + xlrd_datas,
    hiddenimports=keyring_hidden + pandas_hidden + openpyxl_hidden + xlrd_hidden + ['keyring.backends.Windows'],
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
    name='WEHAGO_카드매입변환기_v5',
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