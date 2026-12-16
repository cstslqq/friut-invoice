# pdf_parser.py
"""PDF 文本层提取：把 PDF 转成 structure_text 可消费的 raw 结构"""
from pathlib import Path

import pdfplumber

MAX_PAGES = 20         # 防止超大 PDF 内存爆炸
MAX_TEXT_LEN = 50000   # 防止文本爆炸


def extract_pdf(pdf_path: str):
    """
    返回 [{"text": str, "score": 1.0}, ...]，与 OCRWorker.finished 的 raw_result["data"] 对齐。
    structure_text 兼容 dict 格式，无需适配器。
    """
    blocks = []
    total_len = 0
    with pdfplumber.open(pdf_path) as pdf:
        pages = pdf.pages[:MAX_PAGES]
        for page in pages:
            text = page.extract_text() or ""
            if not text.strip():
                continue
            for line in text.split("\n"):
                line = line.strip()
                if not line:
                    continue
                blocks.append({"text": line, "score": 1.0})
                total_len += len(line)
            if total_len > MAX_TEXT_LEN:
                break
    return blocks


def has_text_layer(pdf_path: str) -> bool:
    """扫描件（无文本层）检测，用于给用户友好提示"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return False
            return bool((pdf.pages[0].extract_text() or "").strip())
    except Exception:
        return False