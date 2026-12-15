# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_all

# ========== 静态资源 ==========
datas = [
    ('models/det', 'models/det'),
    ('models/rec', 'models/rec'),
    ('models/cls', 'models/cls'),
    ('app.ico', '.'),          # 图标打到根目录
    ('version.json', '.'),     # v1.1.1 新增：本地版本清单（离线兜底）
]

binaries = []
hiddenimports = [
    'paddleocr', 'paddle', 'pyclipper', 'shapely', 'pypinyin',
    'imghdr', 'skimage', 'lmdb', 'numpy',
    'scipy.special._cdflib',  # 修复 scipy 缺少 _cdflib 的报错

    # ===== v1.1.1 新增：本项目模块 =====
    'settings',
    'updater',

    # ===== v1.1.1 新增：openpyxl 导出 Excel =====
    'openpyxl',
    'openpyxl.cell._writer',
    'openpyxl.styles',
    'openpyxl.utils',
    'openpyxl.workbook',
]

# ========== 核心修复：强制收集所有大库 ==========
tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('paddleocr')
datas += tmp_datas
binaries += tmp_binaries
hiddenimports += tmp_hiddenimports

# 收集 paddle 并【过滤掉庞大的 GPU 库】
tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('paddle')
datas += tmp_datas
hiddenimports += tmp_hiddenimports
for src, dest in tmp_binaries:
    filename = os.path.basename(src).lower()
    if ('paddle' in src and 'libs' in src):
        if any(gpu_keyword in filename for gpu_keyword in ['cuda', 'cudnn', 'cublas', 'curand', 'nvrtc']):
            continue  # 跳过 GPU 库
    binaries.append((src, dest))

tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('skimage')
datas += tmp_datas
binaries += tmp_binaries
hiddenimports += tmp_hiddenimports

tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('imgaug')
datas += tmp_datas
binaries += tmp_binaries
hiddenimports += tmp_hiddenimports

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # 移除科学计算不需要的庞大依赖（这些安全，可以排除）
        'matplotlib', 'pandas', 'sklearn',
        'IPython', 'jupyter', 'notebook', 'tkinter',
        'modelscope', 'pytest', 'sphinx',

        # 剔除完全没用到的第三方库
        'pymupdf', 'fitz', 'lxml', 'Cython', 'docx', 'chardet',

        # PySide6 深度瘦身
        'PySide6.QtWebEngineCore',
        'PySide6.QtWebEngineWidgets',
        'PySide6.QtWebChannel',
        'PySide6.Qt3DCore',
        'PySide6.QtMultimedia',
        'PySide6.QtMultimediaWidgets',
        'PySide6.QtNetwork',
        'PySide6.QtPdf',
        'PySide6.QtPdfWidgets',
        'PySide6.QtQml',
        'PySide6.QtQuick',
        'PySide6.QtQuick3D',
        'PySide6.QtQuickWidgets',
        'PySide6.QtSql',
        'PySide6.QtTest',
        'PySide6.QtCharts',
        'PySide6.QtDataVisualization',
        'PySide6.translations',
        'PySide6.QtTranslations',

        # 【千万别在这里写 'paddle', 'paddleocr', 'skimage', 'numpy'】
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=None,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=None)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='FruitInvoice',
    icon='app.ico',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='FruitInvoice',
)