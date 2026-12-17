# prepare_models.py
"""准备 RapidOCR ONNX 模型到 ./models/{det,rec,cls}.onnx"""
import shutil
from pathlib import Path

from rapidocr_onnxruntime import RapidOCR

TARGET = Path(__file__).parent / "models"
TARGET.mkdir(parents=True, exist_ok=True)

# RapidOCR 首次运行会自动下载/解压模型到缓存；也可从包内目录复制
try:
    from rapidocr_onnxruntime import config
    from rapidocr_onnxruntime.utils import download_model
except Exception:
    config = None

print("[1/2] 触发 RapidOCR 模型准备 ...")
RapidOCR()  # 首次调用会准备模型

print("[2/2] 从 rapidocr 包内复制模型到项目 models/ ...")
# 具体路径按实际安装的 rapidocr_onnxruntime 结构确认
import rapidocr_onnxruntime
pkg_root = Path(rapidocr_onnxruntime.__file__).parent
for name, target_name in [
    ("models/det.onnx", "det.onnx"),
    ("models/rec.onnx", "rec.onnx"),
    ("models/cls.onnx", "cls.onnx"),
]:
    src = pkg_root / name
    if src.exists():
        shutil.copy2(src, TARGET / target_name)
        print(f"  copied {name} -> models/{target_name}")
    else:
        print(f"  [WARN] 未找到 {src}")

print("完成。断网后运行 main.py 验证无下载行为。")