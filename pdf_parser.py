# pdf_parser.py
"""
PDF 文本层提取：
- 主路径：pdfplumber（pdfminer.six）
- 备用路径：pypdfium2 文本提取（pdfium 内置解密，不依赖 cryptography）
- 先自行读取 bytes + 校验 PDF 头，避免打包后各库直接读路径时的环境差异
- 检测 E-SafeNet 等文档透明加密系统密文，给出明确提示
"""
import io
import logging
import os
import sys

logger = logging.getLogger(__name__)

MAX_PAGES = 20
MAX_TEXT_LEN = 50000


def _read_pdf_bytes(pdf_path: str) -> bytes:
    """
    多重读取兜底：
      1) open().read()
      2) pathlib.Path.read_bytes()
      3) subprocess 调 PowerShell 读取（绕过同进程 API hook）
    任何一步读到 %PDF- 就返回；都失败时检测透明加密密文特征并给出明确提示。
    """
    import hashlib
    import subprocess
    import tempfile

    print(f"[PDFParser] path={pdf_path!r}")
    try:
        size = os.path.getsize(pdf_path)
        print(f"[PDFParser] exists=True size={size}")
    except Exception as e:
        print(f"[PDFParser] stat failed: {e!r}")

    def _is_pdf(data):
        return data[:5] == b"%PDF-"

    def _fix_prefix(data):
        if _is_pdf(data):
            return data
        stripped = data.lstrip(b"\xef\xbb\xbf \t\r\n")
        if _is_pdf(stripped):
            return stripped
        pos = data.find(b"%PDF-")
        if pos > 0:
            return data[pos:]
        return None

    # 1) open()
    try:
        with open(pdf_path, "rb") as f:
            d = f.read()
        print(
            f"[PDFParser] open() head={d[:16]!r} "
            f"sha256={hashlib.sha256(d).hexdigest()}"
        )
        fixed = _fix_prefix(d)
        if fixed is not None:
            return fixed
    except Exception as e:
        print(f"[PDFParser] open() 失败: {e!r}")

    # 2) Path.read_bytes()
    try:
        from pathlib import Path
        d = Path(pdf_path).read_bytes()
        print(
            f"[PDFParser] Path.read_bytes() head={d[:16]!r} "
            f"sha256={hashlib.sha256(d).hexdigest()}"
        )
        fixed = _fix_prefix(d)
        if fixed is not None:
            return fixed
    except Exception as e:
        print(f"[PDFParser] Path.read_bytes() 失败: {e!r}")

    # 3) subprocess + PowerShell 读（与主进程 API 隔离）
    if sys.platform == "win32":
        tmp_path = None
        try:
            with tempfile.NamedTemporaryFile(suffix=".bin", delete=False) as tmp:
                tmp_path = tmp.name
            ps = (
                "$bytes=[System.IO.File]::ReadAllBytes('"
                + pdf_path.replace("'", "''")
                + "');"
                + "[System.IO.File]::WriteAllBytes('"
                + tmp_path.replace("'", "''")
                + "',$bytes)"
            )
            r = subprocess.run(
                ["powershell", "-NoProfile", "-Command", ps],
                capture_output=True,
                timeout=10,
                creationflags=0x08000000,  # CREATE_NO_WINDOW
            )
            if r.returncode == 0 and os.path.exists(tmp_path):
                with open(tmp_path, "rb") as f:
                    d = f.read()
                print(
                    f"[PDFParser] powershell head={d[:16]!r} "
                    f"sha256={hashlib.sha256(d).hexdigest()}"
                )
                fixed = _fix_prefix(d)
                if fixed is not None:
                    return fixed
        except Exception as e:
            print(f"[PDFParser] powershell 兜底失败: {e!r}")
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass

    # 全部读取路径都失败：检测透明加密系统密文特征
    try:
        with open(pdf_path, "rb") as f:
            probe = f.read(64)
    except Exception:
        probe = b""

    enc_markers = (b"E-Sa", b"E-Safe", b"ESAFENET", b"IPG", b"TrustView")
    if any(m in probe for m in enc_markers):
        raise RuntimeError(
            "检测到该 PDF 被单位文档加密系统（亿赛通 E-SafeNet 等）透明加密，"
            "当前程序不在白名单中，读到的是密文。\n"
            "解决方案：请 IT 将 FruitInvoice.exe 加入加密系统受信任进程；"
            "或先用白名单程序（Adobe/WPS/浏览器）打开 PDF 另存为明文副本再拖入；"
            "也可改用截图识别。"
        )

    raise RuntimeError(
        f"文件路径 {pdf_path} 存在，但多次读取均得不到合法 %PDF- 头。"
        f"可能是杀毒软件实时防护拦截；请将 FruitInvoice.exe 及其目录加入信任区后重试。"
    )


def _extract_via_pdfplumber_bytes(data: bytes):
    import pdfplumber

    blocks = []
    total_len = 0
    stream = io.BytesIO(data)
    with pdfplumber.open(stream) as pdf:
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


def _extract_via_pypdfium2_bytes(data: bytes):
    import pypdfium2 as pdfium

    blocks = []
    total_len = 0
    pdf = pdfium.PdfDocument(data)
    try:
        num_pages = len(pdf)
        for i in range(min(num_pages, MAX_PAGES)):
            page = pdf[i]
            text = ""
            try:
                textpage = page.get_textpage()
                try:
                    if hasattr(textpage, "get_text_range"):
                        text = textpage.get_text_range()
                    else:
                        text = textpage.get_text_bounded()
                finally:
                    try:
                        textpage.close()
                    except Exception:
                        pass
            finally:
                try:
                    page.close()
                except Exception:
                    pass

            if not text or not text.strip():
                continue
            for line in text.split("\n"):
                line = line.strip()
                if not line:
                    continue
                blocks.append({"text": line, "score": 1.0})
                total_len += len(line)
            if total_len > MAX_TEXT_LEN:
                break
    finally:
        try:
            pdf.close()
        except Exception:
            pass
    return blocks


def extract_pdf(pdf_path: str):
    """
    返回 [{"text": str, "score": 1.0}, ...]，与 OCRWorker.finished 的 raw_result["data"] 对齐。
    主：pdfplumber；备：pypdfium2。都失败时抛最后一个异常。
    """
    # 0) 先读字节并校验头（诊断 + 隔离路径/环境差异）
    data = _read_pdf_bytes(pdf_path)

    last_err = None

    # 1) 首选 pdfplumber
    try:
        blocks = _extract_via_pdfplumber_bytes(data)
        if blocks:
            return blocks
        last_err = RuntimeError("pdfplumber 未提取到文本")
    except Exception as e:
        last_err = e
        logger.warning("pdfplumber 解析失败，尝试 pypdfium2 文本提取: %s", e)

    # 2) 回退 pypdfium2
    try:
        blocks = _extract_via_pypdfium2_bytes(data)
        if blocks:
            logger.info("pypdfium2 文本提取成功（pdfplumber 失败，已回退）")
            return blocks
    except Exception as e:
        logger.warning("pypdfium2 文本提取也失败: %s", e)

    if last_err is not None:
        raise last_err
    return []


def has_text_layer(pdf_path: str) -> bool:
    """扫描件（无文本层）检测"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return False
            return bool((pdf.pages[0].extract_text() or "").strip())
    except Exception:
        return False