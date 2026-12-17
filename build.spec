# -*- mode: python ; coding: utf-8 -*-
import os
from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

# ========== 静态资源 ==========
datas = [
    ('app.ico', '.'),          # 图标打到根目录
    ('version.json', '.'),     # 本地版本清单（离线兜底）
]

# 方案 A：RapidOCR 使用外置 ONNX 模型时，将 models 目录整体带入
# 目录内容：models/det.onnx、models/rec.onnx、models/cls.onnx
if os.path.isdir('models'):
    datas.append(('models', 'models'))

binaries = []

hiddenimports = [
    # ===== 本项目模块 =====
    'settings',
    'updater',
    'pdf_parser',
    'pdf_worker',

    # ===== 图像 / 基础库 =====
    'cv2',
    'numpy',
    'PIL',
    'PIL.Image',
    'PIL.ImageQt',

    # ===== RapidOCR 运行时依赖 =====
    'rapidocr_onnxruntime',
    'onnxruntime',
    'yaml',
    'six',
    'pyclipper',
    'shapely',

    # ===== openpyxl 导出 Excel =====
    'openpyxl',
    'openpyxl.cell._writer',
    'openpyxl.styles',
    'openpyxl.utils',
    'openpyxl.workbook',

    # ===== PDF 直读：pdfplumber / pdfminer =====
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

    # ===== PDF 直读：pdfminer 运行时依赖 =====
    'charset_normalizer',
    'chardet',
    'cryptography',
    'cryptography.fernet',
    'cryptography.hazmat',
    'cryptography.hazmat.backends',
    'cryptography.hazmat.primitives',
    'cryptography.hazmat.primitives.ciphers',

    # ===== PDF 内嵌预览：pypdfium2 =====
    'pypdfium2',
    'pypdfium2_raw',
]

# ========== RapidOCR / ONNX Runtime 完整收集 ==========
for pkg in ('rapidocr_onnxruntime', 'onnxruntime'):
    try:
        tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all(pkg)
        datas += tmp_datas
        binaries += tmp_binaries
        hiddenimports += tmp_hiddenimports
        print(f"[OK] collect_all({pkg})")
    except Exception as e:
        print(f"[WARN] collect_all({pkg}) 失败: {e}")

# RapidOCR 包内可能有 config.yaml / models 等数据文件，显式再收集一次兜底
try:
    datas += collect_data_files('rapidocr_onnxruntime')
except Exception as e:
    print(f"[WARN] collect_data_files(rapidocr_onnxruntime) 失败: {e}")

# ========== PDF 解析：显式收集 data / 子模块 ==========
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

# ========== PDF 内嵌预览：pypdfium2 显式收集 ==========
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

# ========== 修复：cryptography / cffi / charset_normalizer 完整收集 ==========
# pdfminer.six 解密带加密标记的电子发票 PDF 需要 cryptography。
# cryptography 的 _rust.pyd / .dll 必须用 collect_all 收集，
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
        # ===== 方案 A：移除 PaddleOCR / PaddlePaddle =====
        'paddle',
        'paddleocr',
        'paddlepaddle',

        # 移除科学计算不需要的庞大依赖
        'matplotlib', 'pandas', 'sklearn',
        'IPython', 'jupyter', 'notebook', 'tkinter',
        'modelscope', 'pytest', 'sphinx',

        # RapidOCR 不需要的旧 OCR 依赖
        'skimage', 'imgaug', 'lmdb', 'pypinyin',

        # 剔除完全没用到的第三方库
        # ⚠️ 不能排除 chardet / charset_normalizer / cryptography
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

        # 【不要在这里写】
        # 'rapidocr_onnxruntime', 'onnxruntime', 'numpy', 'cv2'
        # 'chardet', 'charset_normalizer', 'cryptography'
        # 'pypdfium2', 'pypdfium2_raw'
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