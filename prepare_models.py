# -*- coding: utf-8 -*-
"""
在联网环境运行一次，将 PaddleOCR 官方 mobile 模型复制到 ./models/{det,rec,cls}
用法: python prepare_models.py
"""
import shutil
from pathlib import Path

from paddleocr import PaddleOCR

TARGET = Path(__file__).parent / "models"

print("[1/2] 触发 PaddleOCR 自动下载 mobile 模型 ...")
PaddleOCR(lang="ch", use_angle_cls=True, use_gpu=False, show_log=False)

cache = Path.home() / ".paddleocr" / "whl"
print("[2/2] 从缓存复制到项目 models/ ...")

found = {"det": [], "rec": [], "cls": []}
for p in cache.rglob("inference.pdmodel"):
    d = p.parent
    name = d.name.lower()
    if "det" in name:
        found["det"].append(d)
    elif "rec" in name:
        found["rec"].append(d)
    elif "cls" in name:
        found["cls"].append(d)

for kind, dirs in found.items():
    if not dirs:
        print(f"  [WARN] 未找到 {kind} 模型")
        continue
    src = sorted(dirs)[-1]
    dst = TARGET / kind
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)
    print(f"  {kind}: {src.name} -> models/{kind}")

print("完成。断网后运行 main.py 验证无下载行为。")