# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_submodules

hiddenimports = ['python_calamine', 'openpyxl', 'numpy', 'pandas', 'matplotlib', 'matplotlib.backends.backend_tkagg', 'customtkinter']
hiddenimports += collect_submodules('customtkinter')


a = Analysis(
    ['varioskan_gui.py'],
    pathex=[],
    binaries=[],
    datas=[('gui', 'gui'), ('mic_analysis.py', '.'), ('fluorimetric_analysis.py', '.'), ('luminometric_analysis.py', '.'), ('experiment_config.py', '.'), ('C:\\Users\\Lenovo\\AppData\\Roaming\\Python\\Python314\\site-packages\\customtkinter', 'customtkinter')],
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
    [],
    exclude_binaries=True,
    name='VarioskanAnalyzer',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='VarioskanAnalyzer',
)
