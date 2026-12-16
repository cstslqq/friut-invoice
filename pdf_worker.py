# pdf_worker.py
import os

from PySide6.QtCore import QObject, Signal

from pdf_parser import extract_pdf


class PDFWorker(QObject):
    """与 OCRWorker 接口完全对齐：finished(dict) / error(str, int)"""
    finished = Signal(dict)
    error = Signal(str, int)

    def __init__(self, pdf_path: str, index: int):
        super().__init__()
        self.pdf_path = pdf_path
        self.index = index

    def run(self):
        try:
            if not os.path.exists(self.pdf_path):
                self.error.emit(f"PDF 文件不存在: {self.pdf_path}", self.index)
                return
            blocks = extract_pdf(self.pdf_path)
            if not blocks:
                self.error.emit("此 PDF 无文本层（可能为扫描件），请截图识别", self.index)
                return
            self.finished.emit({
                "type": "text",
                "data": blocks,
                "avg_score": 1.0,
                "index": self.index,
                "source": "pdf_text",
            })
        except Exception as e:
            msg = str(e)
            if "PDFPasswordIncorrect" in msg or "password" in msg.lower():
                msg = "PDF 已加密，请先解密后再拖入"
            self.error.emit(f"PDF 解析失败：{msg}", self.index)