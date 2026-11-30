import logging
from pathlib import Path

from PySide6.QtCore import QObject, Signal

logging.getLogger("ppocr").setLevel(logging.ERROR)
logging.getLogger("paddle").setLevel(logging.ERROR)

from paddleocr import PaddleOCR

BASE = Path(__file__).parent
MODEL_DIR = BASE / "models"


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
            result = ocr.ocr(self.image_path, cls=True)
            lines = []
            if result and result[0]:
                for line in result[0]:
                    lines.append(line[1][0])
            self.finished.emit({"type": "text", "data": lines})
        except Exception as e:
            self.error.emit(str(e))