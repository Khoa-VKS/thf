# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [('logo_vks.ico', '.'), ('logo_header_vksnd_tphcm.png', '.'), ('qlahs_app/poster_template.html', 'qlahs_app')]
binaries = []
hiddenimports = [
    'qlahs_app.hsksdt',
    'qlahs_app.hsksdt.core',
    'qlahs_app.hsksdt.excel_enhancer',
    'qlahs_app.hsksdt.poster_generator',
    'qlahs_app.hsksdt.config_store',
    'qlahs_app.hsksdt.audit_logger',
    'qlahs_app.hsksdt.dialog',
    'PIL',
    'PIL.Image',
    'PIL.ImageDraw',
    'PIL.ImageFont',
    'PIL.ImageTk',
    'win32com',
    'win32com.client',
    'win32timezone',
    'win32api',
    'pythoncom',
    'pywintypes',
]
tmp_ret = collect_all('openpyxl')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('et_xmlfile')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['Phan_Mem_Chuan_Hoa_QLAHS_Desktop.py'],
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
    name='Phan_Mem_Chuan_Hoa_QLAHS_v1.2',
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
    icon=['logo_vks.ico'],
)
