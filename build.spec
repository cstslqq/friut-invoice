# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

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

    # ===== v1.1.1 本项目模块 =====
    'settings',
    'updater',

    # ===== v1.1.1 openpyxl 导出 Excel =====
    'openpyxl',
    'openpyxl.cell._writer',
    'openpyxl.styles',
    'openpyxl.utils',
    'openpyxl.workbook',

    # ===== v1.2.0 PDF 直读：本项目模块 =====
    'pdf_parser',
    'pdf_worker',

    # ===== v1.2.0 PDF 直读：pdfplumber / pdfminer =====
    'pdfplumber',
    'pdfminer',
    'pdfminer.high_level',
    'pdfminer.layout',
    'pdfminer.pdfinterp',
    'pdfminer.converter',
    'pdfminer.pdfpage',
    'pdfminer.psparser',
    'pdfminer.pdfdocument',
    'pdfminer.pdftypes',
    'pdfminer.utils',
    'pdfminer.pdffont',
    'pdfminer.pdfdevice',
    'pdfminer.pdfparser',
    'pdfminer.cmapdb',

    # ===== v1.2.0 PDF 直读：pdfminer 运行时依赖 =====
    # charset_normalizer：pdfminer.six >= 20221105 使用的字符集检测
    # chardet：兼容老版本 pdfminer.six
    'charset_normalizer',
    'chardet',
    'cryptography',
    'cryptography.fernet',
    'cryptography.hazmat',
    'cryptography.hazmat.backends',
    'cryptography.hazmat.primitives',
    'cryptography.hazmat.primitives.ciphers',

    # ===== v1.2.0 PDF 内嵌预览（pypdfium2 渲染到 QPixmap）=====
    'pypdfium2',
    'pypdfium2_raw',
    'PIL',
    'PIL.Image',
    'PIL.ImageQt',
]

# ========== 核心修复：强制收集大库 ==========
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

# ========== v1.2.0 PDF 解析：显式收集 data / 子模块 ==========
# pdfminer 有 cmap 数据文件（Adobe-GB1/Japan1/CNS1/Korea1 等字符映射）需要随包携带
try:
    datas += collect_data_files('pdfminer')
except Exception as e:
    print(f"[WARN] collect_data_files(pdfminer) 失败: {e}")

try:
    hiddenimports += collect_submodules('pdfminer')
except Exception as e:
    print(f"[WARN] collect_submodules(pdfminer) 失败: {e}")

try:
    hiddenimports += collect_submodules('pdfplumber')
except Exception as e:
    print(f"[WARN] collect_submodules(pdfplumber) 失败: {e}")

# charset_normalizer 有 md__mypyc 等数据文件，保险起见也收集
try:
    datas += collect_data_files('charset_normalizer')
except Exception:
    pass

# ========== v1.2.0 PDF 内嵌预览：pypdfium2 显式收集 ==========
# pypdfium2 自带 pdfium.dll（Windows 下是 pypdfium2_raw/pdfium.dll），必须随包
try:
    tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('pypdfium2')
    datas += tmp_datas
    binaries += tmp_binaries
    hiddenimports += tmp_hiddenimports
except Exception as e:
    print(f"[WARN] collect_all(pypdfium2) 失败: {e}")

try:
    tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all('pypdfium2_raw')
    datas += tmp_datas
    binaries += tmp_binaries
    hiddenimports += tmp_hiddenimports
except Exception as e:
    print(f"[WARN] collect_all(pypdfium2_raw) 失败: {e}")
	
# ========== v1.2.0 修复：cryptography / cffi / charset_normalizer 必须完整收集 ==========
# 原因：pdfminer.six 解密带加密标记的电子发票 PDF 需要 cryptography。
# 仅写 hiddenimports 不够，cryptography 的 _rust.pyd / .dll 必须用 collect_all 收集，
# 否则打包后解密失败，报 "No /Root object! - Is this really a PDF?"。
for pkg in ('cryptography', 'cffi', 'charset_normalizer', 'chardet'):
    try:
        tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all(pkg)
        datas += tmp_datas
        binaries += tmp_binaries
        hiddenimports += tmp_hiddenimports
        print(f"[OK] collect_all({pkg})")
    except Exception as e:
        print(f"[WARN] collect_all({pkg}) 失败: {e}")	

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
        # ⚠️ v1.2.0 不能排除 chardet / charset_normalizer（pdfminer 需要）
        'pymupdf', 'fitz', 'lxml', 'Cython', 'docx',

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
        # 【千万别在这里写 'chardet', 'charset_normalizer', 'cryptography'】
        # 【千万别在这里写 'pypdfium2', 'pypdfium2_raw'】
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