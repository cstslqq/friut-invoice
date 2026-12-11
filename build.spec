# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

# 初始化打包列表
datas = [
    ('models/det', 'models/det'),
    ('models/rec', 'models/rec'),
    ('models/cls', 'models/cls'),
	('app.ico', '.'),  # <--- 新增这一行，把图标打包到根目录
]
binaries = []
# 显式添加极易漏掉的依赖
hiddenimports = [
    'paddleocr', 'paddle', 'pyclipper', 'shapely', 'pypinyin', 
    'imghdr', 'skimage', 'lmdb',
    'scipy.special._cdflib'  # 修复 scipy 缺少 _cdflib 的报错
]

# 核心修复：强制收集 paddleocr 和 paddle 的所有数据文件、二进制文件和隐藏模块
tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('paddleocr')
datas += tmp_datas
binaries += tmp_binaries
hiddenimports += tmp_hiddenimports

tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('paddle')
datas += tmp_datas
binaries += tmp_binaries
hiddenimports += tmp_hiddenimports

# 为了保证 skimage 能正常工作，强制收集 scikit-image 的全部文件
tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('skimage')
datas += tmp_datas
binaries += tmp_binaries
hiddenimports += tmp_hiddenimports

# 强制收集 imgaug 的全部文件，解决缺少 imgaug 的报错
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
        # 移除 PaddleOCR / 科学计算不需要的庞大依赖
        'matplotlib', 'pandas', 'sklearn',
        'IPython', 'jupyter', 'notebook', 'tkinter',
        'modelscope', 'pytest', 'sphinx',
        
        # 【P0 优化】剔除无关的 PySide6 子模块，显著减小打包体积
        # 由于本程序纯离线且界面简单，以下高级/网络/多媒体模块完全用不到
        'PySide6.QtWebEngineCore', 
        'PySide6.QtWebEngineWidgets',
        'PySide6.QtWebChannel',
        'PySide6.Qt3DCore', 
        'PySide6.QtMultimedia',
        'PySide6.QtMultimediaWidgets',
        'PySide6.QtNetwork',       # 纯离线应用无需 Qt 的网络模块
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
    exclude_binaries=True,     # 保持 True 即可生成免安装的文件夹版（绿色版）
    name='FruitInvoice',
    icon='app.ico',            # 添加程序图标
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,             # 关闭黑框控制台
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