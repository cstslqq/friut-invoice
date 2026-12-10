import logging
from pathlib import Path
import cv2
import numpy as np

from PySide6.QtCore import QObject, Signal

logging.getLogger("ppocr").setLevel(logging.ERROR)
logging.getLogger("paddle").setLevel(logging.ERROR)

from paddleocr import PaddleOCR

BASE = Path(__file__).parent
MODEL_DIR = BASE / "models"


def preprocess_image(image_path: str) -> str:
    """P0 优化：倾斜校正 + 二维码屏蔽"""
    img = cv2.imread(image_path)
    if img is None:
        return image_path
    
    # 1. 屏蔽二维码区域（避免二维码密集纹理干扰识别）
    detector = cv2.QRCodeDetector()
    try:
        retval, points, _ = detector.detectAndDecode(img)
        if retval and points is not None:
            pts = points.astype(int)
            cv2.fillPoly(img, [pts], (255, 255, 255))
    except Exception:
        pass

    # 2. 倾斜校正
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    coords = np.column_stack(np.where(thresh > 0))
    if len(coords) > 0:
        angle = cv2.minAreaRect(coords)[-1]
        if angle < -45:
            angle = -(90 + angle)
        else:
            angle = -angle
            
        # 只对小幅度倾斜进行校正
        if 0.5 < abs(angle) < 15:
            (h, w) = img.shape[:2]
            center = (w // 2, h // 2)
            M = cv2.getRotationMatrix2D(center, angle, 1.0)
            img = cv2.warpAffine(img, M, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE)

    # 保存预处理后的临时文件
    tmp_path = str(BASE / f".prep_{Path(image_path).name}")
    cv2.imwrite(tmp_path, img)
    return tmp_path


class OCRWorker(QObject):
    finished = Signal(dict)
    error = Signal(str)

    _ocr_instance = None

    def __init__(self, image_path: str):
        super().__init__()
        self.image_path = image_path

    @classmethod
    def get_ocr(cls):
        if cls._ocr_instance is None:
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
            # 执行预处理
            preprocessed_path = preprocess_image(self.image_path)
            
            result = ocr.ocr(preprocessed_path, cls=True)
            lines = []
            if result and result[0]:
                for line in result[0]:
                    text = line[1][0]
                    score = line[1][1]
                    lines.append({"text": text, "score": score})
            
            # 计算平均置信度
            avg_score = sum([l["score"] for l in lines]) / len(lines) if lines else 0
            
            # 清理临时文件
            if preprocessed_path != self.image_path and Path(preprocessed_path).exists():
                try:
                    Path(preprocessed_path).unlink()
                except:
                    pass

            self.finished.emit({"type": "text", "data": lines, "avg_score": avg_score})
        except Exception as e:
            self.error.emit(str(e))