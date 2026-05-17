# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = []
binaries = []
hiddenimports = ['translation_release.extraction', 'translation_release.replace', 'translation_release.character_counter', 'translation_release.translation_ui_full', 'translation_release.ui_launcher', 'translation_release.api_key_provider', 'translation_release.docm_caption_4', 'translation_release.emailurlcheck_6', 'translation_release.extract_all_3', 'translation_release.extract_icon_1', 'translation_release.replace_all_5', 'translation_release.replace_icon_2', 'translation_release.filter_all', 'translation_release.TranslationLogger']
tmp_ret = collect_all('translation_release')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['run_gui.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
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
    name='DocTranslatorApp',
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
    version='version_info.txt',
)
