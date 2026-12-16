# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all, collect_submodules

play_binaries, play_datas, play_hidden = collect_all('playwright')
key_binaries, key_datas, key_hidden = collect_all('keyring')
pandas_hidden = collect_submodules('pandas')

a = Analysis(
    ['WEHAGO_카드매입변환기.py'],
    pathex=[],
    binaries=play_binaries + key_binaries,
    datas=play_datas + key_datas,
    hiddenimports=play_hidden + key_hidden + pandas_hidden + [
        'openpyxl', 'xlrd', 'keyring.backends.Windows'
    ],
    hookspath=[], hooksconfig={}, runtime_hooks=[], excludes=[], noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name='WEHAGO_카드매입자동수집기_v4',
    debug=False, bootloader_ignore_signals=False, strip=False, upx=True,
    console=False, disable_windowed_traceback=False,
)