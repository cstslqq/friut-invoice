# ocr_worker.py
import os
import sys
import threading
import uuid
import logging
from pathlib import Path

# ===== 必须在导入 cv2 / numpy / onnxruntime 之前设置 =====
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("KMP_DUPLICATE_LIB_OK", "TRUE")

import numpy as np
from PySide6.QtCore import QObject, Signal

logging.getLogger("ppocr").setLevel(logging.ERROR)
logging.getLogger("paddle").setLevel(logging.ERROR)

BASE = Path(__file__).parent
MODEL_DIR = BASE / "models"

_ocr_lock = threading.Lock()
_init_lock = threading.Lock()


def preprocess_image(image_path: str) -> str:
    """倾斜校正 + 二维码屏蔽 + 兼容中文路径；cv2 延迟导入避免 DLL 冲突"""
    import cv2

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
            img = cv2.warpAffine(
                img, M, (w, h),
                flags=cv2.INTER_CUBIC,
                borderMode=cv2.BORDER_REPLICATE,
            )

    tmp_path = str(BASE / f".prep_{uuid.uuid4().hex}.png")
    cv2.imencode(".png", img)[1].tofile(tmp_path)
    return tmp_path


def _prepare_onnxruntime_env():
    """把 onnxruntime/capi 加入 DLL 搜索路径，并再次确保环境变量"""
    os.environ["OMP_NUM_THREADS"] = "1"
    os.environ["MKL_NUM_THREADS"] = "1"
    os.environ["KMP_DUPLICATE_LIB_OK"] = "TRUE"

    try:
        import importlib.util
        spec = importlib.util.find_spec("onnxruntime")
        if spec and spec.origin:
            ort_dir = Path(spec.origin).parent
            capi_dir = ort_dir / "capi"
            if capi_dir.is_dir():
                try:
                    os.add_dll_directory(str(capi_dir))
                except Exception:
                    pass
                os.environ["PATH"] = str(capi_dir) + os.pathsep + os.environ.get("PATH", "")
                print(f"[OCR] 已加入 DLL 搜索路径: {capi_dir}")
    except Exception as e:
        print(f"[OCR] 准备 onnxruntime DLL 路径失败: {e!r}")


def _check_env_versions():
    """环境兼容性检查：给出明确错误而不是底层 DLL 报错"""
    try:
        np_ver = np.__version__
    except Exception:
        np_ver = "unknown"

    if isinstance(np_ver, str) and np_ver.startswith("2."):
        raise RuntimeError(
            f"当前 numpy 版本为 {np_ver}，onnxruntime 需要 numpy 1.x。"
            "请执行：pip install \"numpy==1.26.4\""
        )

    try:
        import importlib.util
        if importlib.util.find_spec("onnxruntime_gpu"):
            print("[OCR] 警告：检测到 onnxruntime-gpu，可能与 CPU 版冲突；建议卸载 onnxruntime-gpu")
    except Exception:
        pass


def _create_rapidocr():
    """安全加载 RapidOCR，失败时给出可操作错误"""
    _prepare_onnxruntime_env()
    _check_env_versions()

    try:
        import onnxruntime as _ort
        print(f"[OCR] onnxruntime={_ort.__version__} providers={_ort.get_available_providers()}")
    except Exception as e:
        raise RuntimeError(
            f"onnxruntime 加载失败：{e}\n\n"
            "请检查：\n"
            "1. numpy 是否为 1.26.4（不能是 2.x）；\n"
            "2. 是否同时安装 onnxruntime-gpu，若有请卸载；\n"
            "3. 是否安装 VC++ 2015-2022 运行库；\n"
            "4. 与 cv2 / paddlepaddle 共存时可能存在 OpenMP/DLL 冲突；\n"
            "5. 可尝试升级 opencv-python-headless 到 4.8+；\n"
            "6. 建议使用干净虚拟环境仅安装 requirements.txt。"
        ) from e

    try:
        from rapidocr_onnxruntime import RapidOCR
    except Exception as e:
        raise RuntimeError(
            f"RapidOCR 导入失败：{e}\n"
            "请执行：pip install -r requirements.txt"
        ) from e

    det_path = MODEL_DIR / "det.onnx"
    rec_path = MODEL_DIR / "rec.onnx"
    cls_path = MODEL_DIR / "cls.onnx"

    kwargs = {}
    if det_path.exists():
        kwargs["det_model_path"] = str(det_path)
    if rec_path.exists():
        kwargs["rec_model_path"] = str(rec_path)
    if cls_path.exists():
        kwargs["cls_model_path"] = str(cls_path)

    if not kwargs:
        print("[OCR] 未找到 models/*.onnx，将使用 RapidOCR 内置模型")

    try:
        if kwargs:
            return RapidOCR(**kwargs)
        return RapidOCR()
    except TypeError:
        return RapidOCR()
    except Exception as e:
        raise RuntimeError(
            f"RapidOCR 初始化失败：{e}\n"
            "请确认 models/det.onnx、models/rec.onnx、models/cls.onnx 是否存在且有效；"
            "或删除 models 目录让 RapidOCR 使用内置模型。"
        ) from e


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
            with _init_lock:
                if cls._ocr_instance is None:
                    cls._ocr_instance = _create_rapidocr()
        return cls._ocr_instance

    def run(self):
        try:
            ocr = self.get_ocr()
            preprocessed_path = preprocess_image(self.image_path)

            with _ocr_lock:
                result, _ = ocr(preprocessed_path)

            lines = []
            if result:
                for item in result:
                    if len(item) >= 3:
                        text = str(item[1])
                        try:
                            score = float(item[2])
                        except Exception:
                            score = 1.0
                        lines.append({"text": text, "score": score})

            avg_score = sum(l["score"] for l in lines) / len(lines) if lines else 0

            if preprocessed_path != self.image_path and Path(preprocessed_path).exists():
                try:
                    Path(preprocessed_path).unlink()
                except Exception:
                    pass

            self.finished.emit({
                "type": "text",
                "data": lines,
                "avg_score": avg_score,
                "index": self.index,
                "source": "ocr",
            })
        except Exception as e:
            self.error.emit(str(e), self.index)