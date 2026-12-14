import logging
from pathlib import Path
import cv2
import numpy as np
import uuid
import threading
import os

from PySide6.QtCore import QObject, Signal

logging.getLogger("ppocr").setLevel(logging.ERROR)
logging.getLogger("paddle").setLevel(logging.ERROR)

BASE = Path(__file__).parent
MODEL_DIR = BASE / "models"

# 全局推理锁（保证同一时刻只有一个线程在调用 C++ 推理）
_ocr_lock = threading.Lock()
# 初始化锁（防止后台预热和前台调用同时初始化，导致内存冲突）
_init_lock = threading.Lock()


def preprocess_image(image_path: str) -> str:
    """P0 优化：倾斜校正 + 二维码屏蔽 + 兼容中文路径"""
    # 【修改点 1】使用 np.fromfile + cv2.imdecode 兼容中文路径读取
    try:
        img = cv2.imdecode(np.fromfile(image_path, dtype=np.uint8), cv2.IMREAD_COLOR)
        if img is None:
            return image_path
    except Exception:
        return image_path
    
    detector = cv2.QRCodeDetector()
    try:
        retval, points, _ = detector.detectAndDecode(img)
        if retval and points is not None:
            pts = points.astype(int)
            cv2.fillPoly(img, [pts], (255, 255, 255))
    except Exception:
        pass

    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    coords = np.column_stack(np.where(thresh > 0))
    if len(coords) > 0:
        angle = cv2.minAreaRect(coords)[-1]
        if angle < -45:
            angle = -(90 + angle)
        else:
            angle = -angle
            
        if 0.5 < abs(angle) < 15:
            (h, w) = img.shape[:2]
            center = (w // 2, h // 2)
            M = cv2.getRotationMatrix2D(center, angle, 1.0)
            img = cv2.warpAffine(img, M, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE)

    tmp_path = str(BASE / f".prep_{uuid.uuid4().hex}.png")
    # 【修改点 2】使用 cv2.imencode 保存临时文件，彻底避开中文路径问题
    cv2.imencode('.png', img)[1].tofile(tmp_path)
    return tmp_path


class OCRWorker(QObject):
    finished = Signal(dict)
    error = Signal(str, int)

    _ocr_instance = None

    def __init__(self, image_path: str, index: int):
        super().__init__()
        self.image_path = image_path
        self.index = index

    @classmethod
    def get_ocr(cls):
        if cls._ocr_instance is None:
            # 双重检查锁定，确保多线程下只初始化一次
            with _init_lock:
                if cls._ocr_instance is None:
                    # 【修改点 3】限制底层数学库的线程数，防止 R6016 报错
                    os.environ["OMP_NUM_THREADS"] = "1"
                    os.environ["MKL_NUM_THREADS"] = "1"
                    
                    from paddleocr import PaddleOCR
                    
                    # 禁用外部模型源检查，略微加快加载速度
                    os.environ["PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK"] = "True"
                    
                    cls._ocr_instance = PaddleOCR(
                        det_model_dir=str(MODEL_DIR / "det"),
                        rec_model_dir=str(MODEL_DIR / "rec"),
                        cls_model_dir=str(MODEL_DIR / "cls"),
                        lang="ch",
                        use_angle_cls=True,
                        use_gpu=False,
                        show_log=False,
                        enable_mkldnn=True,
                    )
        return cls._ocr_instance

    def run(self):
        try:
            ocr = self.get_ocr()
            preprocessed_path = preprocess_image(self.image_path)
            
            with _ocr_lock:
                result = ocr.ocr(preprocessed_path, cls=True)
                
            lines = []
            if result and result[0]:
                for line in result[0]:
                    text = line[1][0]
                    score = line[1][1]
                    lines.append({"text": text, "score": score})
            
            avg_score = sum([l["score"] for l in lines]) / len(lines) if lines else 0
            
            if preprocessed_path != self.image_path and Path(preprocessed_path).exists():
                try:
                    Path(preprocessed_path).unlink()
                except:
                    pass

            self.finished.emit({"type": "text", "data": lines, "avg_score": avg_score, "index": self.index})
        except Exception as e:
            self.error.emit(str(e), self.index)