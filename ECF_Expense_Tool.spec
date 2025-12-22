# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all
import os

# Collect all data files that need to be bundled
datas = [
    ('excel_format_knowledge.json', '.'),
    ('description_learning.json', '.'),
    ('config.yaml', '.'),
]

# Only include description_learning.json if it exists
if not os.path.exists('description_learning.json'):
    datas = [d for d in datas if 'description_learning.json' not in d[0]]

binaries = []
hiddenimports = [
    'win32com.client', 'win32com', 'pywintypes', 
    'pandas', 'openpyxl', 'yaml', 'dotenv', 'requests', 'pypdf', 
    'json', 're', 'datetime', 'shutil', 'tkinter', 'tkinter.filedialog',
    'src.expense_processor', 'src.excel_writer_xls', 'src.excel_writer',
    'src.file_renamer', 'src.transportation_matcher', 'src.deepseek_api',
    'src.deepseek_service', 'src.config_loader', 'src.excel_analyzer',
    'src.excel_knowledge_base', 'src.pdf_extractor', 'src.api_monitor',
    'src.auto_filler', 'src.user_prompter', 'src.normalization',
    'src.parsers.generic_parser', 'src.parsers.didi_parser', 
    'src.parsers.yuedao_parser', 'src.parsers.coffee_parser', 
    'src.parsers.mobile_parser'
]

# Collect win32com and pywintypes dependencies
tmp_ret = collect_all('win32com')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]
tmp_ret = collect_all('pywintypes')
datas += tmp_ret[0]; binaries += tmp_ret[1]; hiddenimports += tmp_ret[2]


a = Analysis(
    ['main.py'],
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
    name='ECF_Expense_Tool',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
