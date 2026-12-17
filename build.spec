# -*- mode: python ; coding: utf-8 -*-
import os
import glob
from pathlib import Path
from PyInstaller.utils.hooks import (
    collect_all, collect_data_files, collect_submodules
)

# ========== 静态资源 ==========
datas = [
    ('app.ico', '.'),
    ('version.json', '.'),
]

# ========== models：只带 RapidOCR 外置 onnx，不再整体带 models 目录 ==========
# 旧 Paddle 模型（models/det、models/rec、models/cls 目录）不应进包。
if os.path.isdir('models'):
    for name in ('det.onnx', 'rec.onnx', 'cls.onnx'):
        p = os.path.join('models', name)
        if os.path.exists(p):
            datas.append((p, 'models'))
            print(f"[INFO] 加入外置模型: {name}")
        else:
            print(f"[INFO] 未找到外置模型: models/{name}（将使用 RapidOCR 内置模型）")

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

# ========== RapidOCR：精确收集（不再 collect_all 整包） ==========
try:
    hiddenimports += collect_submodules('rapidocr_onnxruntime')
except Exception as e:
    print(f"[WARN] collect_submodules(rapidocr_onnxruntime) 失败: {e}")

try:
    datas += collect_data_files('rapidocr_onnxruntime', include_py_files=False)
except Exception as e:
    print(f"[WARN] collect_data_files(rapidocr_onnxruntime) 失败: {e}")

# ========== onnxruntime：精确收集模块 + capi 必要 dll ==========
try:
    hiddenimports += collect_submodules('onnxruntime')
except Exception as e:
    print(f"[WARN] collect_submodules(onnxruntime) 失败: {e}")

try:
    import onnxruntime
    ort_pkg = Path(onnxruntime.__file__).parent
    capi_dir = ort_pkg / 'capi'
    print(f"[INFO] onnxruntime: {ort_pkg}")
    if capi_dir.is_dir():
        for f in capi_dir.iterdir():
            name = f.name.lower()
            if f.suffix.lower() in ('.pyd', '.dll'):
                if name.startswith('onnxruntime_pybind11_state') or \
                   name.startswith('onnxruntime_providers_shared'):
                    binaries.append((str(f), 'onnxruntime/capi'))
                    print(f"[OK] onnxruntime binary: {f.name}")
except Exception as e:
    print(f"[WARN] 收集 onnxruntime/capi 失败: {e}")

# ========== PDF 解析：显式收集 data / 子模块 ==========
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

try:
    datas += collect_data_files('charset_normalizer')
except Exception:
    pass

# ========== PDF 内嵌预览：pypdfium2 dll ==========
try:
    import pypdfium2_raw
    raw_pkg = Path(pypdfium2_raw.__file__).parent
    for f in raw_pkg.rglob('*.dll'):
        binaries.append((str(f), 'pypdfium2_raw'))
        print(f"[OK] pypdfium2 dll: {f.name}")
except Exception as e:
    print(f"[WARN] 收集 pypdfium2_raw dll 失败: {e}")

# ========== cryptography / cffi / charset_normalizer / chardet ==========
for pkg in ('cryptography', 'cffi', 'charset_normalizer', 'chardet'):
    try:
        tmp_datas, tmp_binaries, tmp_hiddenimports = collect_all(pkg)
        datas += tmp_datas
        binaries += tmp_binaries
        hiddenimports += tmp_hiddenimports
        print(f"[OK] collect_all({pkg})")
    except Exception as e:
        print(f"[WARN] collect_all({pkg}) 失败: {e}")

# ========== VC++ 运行库 ==========
vc_patterns = [
    r"C:\Windows\System32\msvcp140*.dll",
    r"C:\Windows\System32\vcruntime140*.dll",
    r"C:\Windows\System32\concrt140.dll",
]
for pattern in vc_patterns:
    for f in glob.glob(pattern):
        binaries.append((f, '.'))
        print(f"[OK] add VC runtime: {f}")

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
        'paddle.metric',
        'paddle.distributed',
        'paddle.fluid',
        'paddle.nn',
        'paddle.static',

        # RapidOCR 不需要的 Paddle 时代依赖
        'skimage',
        'imgaug',
        'lmdb',
        'pypinyin',

        # RapidOCR 不需要 scipy
        'scipy',
        'scipy.sparse',
        'scipy.special',
        'scipy.ndimage',
        'scipy.linalg',
        'scipy.optimize',
        'scipy.io',
        'scipy.signal',

        # 科学计算无关
        'matplotlib', 'pandas', 'sklearn',
        'IPython', 'jupyter', 'notebook', 'tkinter',
        'modelscope', 'pytest', 'sphinx',

        # 排除 GPU 版 onnxruntime
        'onnxruntime_gpu',
        'onnxruntime.capi.onnxruntime_pybind11_state_gpu',
        'onnxruntime.tools',
        'onnxruntime.transformers',

        # numpy 测试/构建
        'numpy.tests',
        'numpy.testing',
        'numpy.distutils',
        'numpy.f2py',

        # rapidocr 测试/文档
        'rapidocr_onnxruntime.tests',
        'rapidocr_onnxruntime.test',
        'rapidocr_onnxruntime.docs',
        'rapidocr_onnxruntime.examples',

        # 无关第三方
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