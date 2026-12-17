# ===== 必须在导入 PySide6 / cv2 / onnxruntime 之前设置 =====
import os
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("KMP_DUPLICATE_LIB_OK", "TRUE")

# ===== 提前加载 onnxruntime，避免与 PySide6 的 VC runtime 冲突 =====
try:
    import onnxruntime as _ort_preload  # noqa: F401
    print(f"[Preload] onnxruntime={_ort_preload.__version__}")
except Exception as _e:
    print(f"[Preload] onnxruntime 预加载失败: {_e!r}")

import sys
import re
import ctypes
import uuid
import tempfile
from ctypes import wintypes
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
from functools import partial

from PySide6.QtCore import (
    Qt, QAbstractNativeEventFilter, QThread, QObject, Signal, QPointF,
    QTimer, QUrl
)
from PySide6.QtGui import (
    QPixmap, QAction, QKeySequence, QGuiApplication, QIcon,
    QColor, QBrush, QImage, QPainter, QPen, QDesktopServices
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem,
    QComboBox, QTextEdit, QFileDialog, QMessageBox, QAbstractItemView,
    QListWidget, QListWidgetItem, QSplitter, QSystemTrayIcon, QMenu,
    QProgressBar, QStyle, QDialog, QScrollArea, QLineEdit, QSpinBox,
    QHeaderView, QCheckBox
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

import database as db
from ocr_worker import OCRWorker
from structurer import structure_text
from formats import to_markdown, to_csv
import settings
from updater import check_for_update
from pdf_worker import PDFWorker

CURRENT_VERSION = "1.3.0"
GITCODE_REPO_URL = "https://gitcode.com/cstslqq/friut-invoice"

BATCH_HEADERS = ["文件名", "发票号码/单号", "开票日期", "金额", "税号", "明细/备注", "其他字段"]

IMAGE_EXTS = ['.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif']
PDF_EXTS = ['.pdf']
ALL_EXTS = IMAGE_EXTS + PDF_EXTS
FILE_DIALOG_FILTER = "发票文件 (*.png *.jpg *.jpeg *.bmp *.tiff *.tif *.pdf)"

WM_HOTKEY = 0x0312
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
VK_O = 0x4F

# ================= 现代化 UI 样式 =================
MODERN_QSS = """
QWidget {
    font-family: "Microsoft YaHei UI", "Segoe UI", "PingFang SC", sans-serif;
    font-size: 13px;
    color: #1F2937;
}
QMainWindow, QDialog {
    background-color: #F3F5F8;
}
QLabel {
    background: transparent;
}
QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 7px;
    padding: 6px 14px;
    color: #1F2328;
    font-weight: 500;
    min-height: 22px;
}
QPushButton:hover {
    background-color: #F3F4F6;
    border-color: #B8C2CC;
}
QPushButton:pressed {
    background-color: #E5E7EB;
}
QPushButton:disabled {
    background-color: #F1F5F9;
    color: #9CA3AF;
    border-color: #E2E8F0;
}
QPushButton#PrimaryBtn {
    background-color: #2563EB;
    border: none;
    color: white;
    font-weight: 600;
}
QPushButton#PrimaryBtn:hover {
    background-color: #1D4ED8;
}
QPushButton#PrimaryBtn:disabled {
    background-color: #93C5FD;
    color: #EFF6FF;
}
QPushButton#CopyBtn {
    background-color: #10B981;
    border: none;
    color: white;
    font-weight: 600;
}
QPushButton#CopyBtn:hover {
    background-color: #059669;
}
QPushButton#CopyBtn:disabled {
    background-color: #A7F3D0;
    color: #ECFDF5;
}
QPushButton#ExportBtn {
    background-color: #4F46E5;
    border: none;
    color: white;
    font-weight: 600;
}
QPushButton#ExportBtn:hover {
    background-color: #4338CA;
}
QPushButton#ExportBtn:disabled {
    background-color: #C7D2FE;
    color: #EEF2FF;
}
QPushButton#HelpBtn {
    background-color: #EEF2F7;
    border: 1px solid #CBD5E1;
    border-radius: 15px;
    min-width: 30px;
    max-width: 30px;
    min-height: 30px;
    max-height: 30px;
    padding: 0px;
    font-weight: 700;
    color: #334155;
}
QPushButton#HelpBtn:hover {
    background-color: #E2E8F0;
}

/* ========== 下拉框统一现代化样式 ========== */
QComboBox {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 7px;
    padding: 6px 32px 6px 12px;
    color: #1F2328;
    min-height: 22px;
    max-height: 22px;
}
QComboBox:hover {
    border-color: #B8C2CC;
    background-color: #F8FAFC;
}
QComboBox:focus {
    border: 1px solid #2563EB;
}
QComboBox:disabled {
    background-color: #F1F5F9;
    color: #9CA3AF;
    border-color: #E2E8F0;
}
QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 30px;
    border: none;
    border-left: 1px solid #E5E7EB;
    border-top-right-radius: 7px;
    border-bottom-right-radius: 7px;
    background-color: transparent;
}
QComboBox::drop-down:hover {
    background-color: #F1F5F9;
}
QComboBox::down-arrow {
    image: url(__ARROW_DOWN__);
    width: 12px;
    height: 12px;
}
QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 6px;
    selection-background-color: #DBEAFE;
    selection-color: #1E3A8A;
    outline: 0;
    padding: 4px;
}
QComboBox QAbstractItemView::item {
    min-height: 28px;
    padding: 4px 10px;
}

/* ========== SpinBox 统一现代样式 ========== */
QSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 7px;
    padding: 6px 28px 6px 10px;
    color: #1F2328;
    min-height: 22px;
    max-height: 22px;
    selection-background-color: #DBEAFE;
    selection-color: #1E3A8A;
}
QSpinBox:hover {
    border-color: #B8C2CC;
}
QSpinBox:focus {
    border: 1px solid #2563EB;
}
QSpinBox::up-button {
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 22px;
    border-left: 1px solid #E5E7EB;
    border-bottom: 1px solid #E5E7EB;
    border-top-right-radius: 7px;
    background-color: #F8FAFC;
}
QSpinBox::down-button {
    subcontrol-origin: border;
    subcontrol-position: bottom right;
    width: 22px;
    border-left: 1px solid #E5E7EB;
    border-bottom-right-radius: 7px;
    background-color: #F8FAFC;
}
QSpinBox::up-button:hover, QSpinBox::down-button:hover {
    background-color: #E2E8F0;
}
QSpinBox::up-arrow {
    image: url(__ARROW_UP__);
    width: 10px;
    height: 10px;
}
QSpinBox::down-arrow {
    image: url(__ARROW_DOWN__);
    width: 10px;
    height: 10px;
}

QLineEdit {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 7px;
    padding: 6px 10px;
    min-height: 22px;
    max-height: 22px;
}
QLineEdit:focus {
    border: 1px solid #2563EB;
}

QMenu {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 6px;
    padding: 4px;
}
QMenu::item {
    padding: 6px 20px;
    border-radius: 4px;
}
QMenu::item:selected {
    background-color: #DBEAFE;
    color: #1E3A8A;
}

QTableWidget {
    background-color: #FFFFFF;
    alternate-background-color: #F8FAFC;
    gridline-color: #E5E7EB;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    selection-background-color: #DBEAFE;
    selection-color: #1E3A8A;
    outline: 0;
}
QHeaderView::section {
    background-color: #EEF2F7;
    color: #374151;
    font-weight: 600;
    padding: 8px 10px;
    border: none;
    border-bottom: 1px solid #D0D7DE;
}
QListWidget, QTextEdit {
    background-color: #FFFFFF;
    border: 1px solid #D0D7DE;
    border-radius: 7px;
    padding: 5px 8px;
}
QListWidget:focus, QTextEdit:focus {
    border: 1px solid #2563EB;
}
QListWidget::item {
    padding: 6px 8px;
    border-radius: 4px;
}
QListWidget::item:selected {
    background-color: #DBEAFE;
    color: #1E3A8A;
}
QProgressBar {
    border: 1px solid #D0D7DE;
    border-radius: 8px;
    background-color: #E5E7EB;
    height: 18px;
    text-align: center;
}
QProgressBar::chunk {
    background-color: #3B82F6;
    border-radius: 7px;
}
QSplitter::handle {
    background-color: #E2E8F0;
    width: 6px;
}
QStatusBar {
    background-color: #EEF2F7;
    border-top: 1px solid #D0D7DE;
}
"""


def build_arrow_icons():
    """运行时生成抗锯齿箭头 PNG，避免 QSS 不支持 CSS 三角形导致出现小黑块"""
    icon_dir = Path(tempfile.gettempdir()) / "fruitinvoice_ui_icons"
    icon_dir.mkdir(parents=True, exist_ok=True)

    def draw_chevron(filename, pointing_down=True, color="#475569", size=24):
        img = QImage(size, size, QImage.Format_ARGB32)
        img.fill(Qt.transparent)
        p = QPainter(img)
        p.setRenderHint(QPainter.Antialiasing, True)
        pen = QPen(QColor(color))
        pen.setWidthF(2.2)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        if pointing_down:
            p.drawLine(QPointF(6, 9), QPointF(12, 15))
            p.drawLine(QPointF(12, 15), QPointF(18, 9))
        else:
            p.drawLine(QPointF(6, 15), QPointF(12, 9))
            p.drawLine(QPointF(12, 9), QPointF(18, 15))
        p.end()

        out = icon_dir / filename
        img.save(str(out), "PNG")
        return out.as_posix()

    return {
        "down": draw_chevron("arrow_down.png", pointing_down=True),
        "up": draw_chevron("arrow_up.png", pointing_down=False),
    }


def get_resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


def parse_amount_sort_key(val):
    s = str(val).replace(",", "").replace("¥", "").replace("￥", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else -1e18


def parse_date_sort_key(val):
    s = str(val).strip()
    m = re.search(r"(\d{4})[-年/.](\d{1,2})[-月/.](\d{1,2})", s)
    if m:
        return f"{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}"
    return s


class SortableTableWidgetItem(QTableWidgetItem):
    def __init__(self, text, sort_key=None):
        super().__init__(text)
        self._sort_key = sort_key if sort_key is not None else str(text)

    def __lt__(self, other):
        if isinstance(other, SortableTableWidgetItem):
            try:
                return self._sort_key < other._sort_key
            except TypeError:
                return str(self._sort_key) < str(other._sort_key)
        return super().__lt__(other)


class HotkeyFilter(QAbstractNativeEventFilter):
    def __init__(self, callback):
        super().__init__()
        self.callback = callback

    def nativeEventFilter(self, eventType, message):
        if sys.platform == 'win32' and (
            eventType == b"windows_generic_MSG" or eventType == b"windows_dispatcher_MSG"
        ):
            msg = ctypes.cast(int(message), ctypes.POINTER(wintypes.MSG)).contents
            if msg.message == WM_HOTKEY and msg.wParam == 1:
                self.callback()
                return True, 0
        return False, 0


class PreloadWorker(QObject):
    finished = Signal()

    def run(self):
        try:
            OCRWorker.get_ocr()
        except Exception as e:
            print("后台预热失败:", e)
        self.finished.emit()


class UpdateCheckThread(QThread):
    """后台检查新版本；emit 结果后线程结束，由 finished → deleteLater 自动回收"""
    update_available = Signal(str, str, str)  # (version, download_url, release_notes)

    def __init__(self, current_version: str, parent=None):
        super().__init__(parent)
        self.current_version = current_version

    def run(self):
        try:
            print(f"[UpdateCheck] 线程启动，当前版本={self.current_version}")
            info = check_for_update(self.current_version)
            if info:
                print(f"[UpdateCheck] 发现新版本 {info.version}，准备 emit 信号")
                self.update_available.emit(
                    info.version, info.download_url, info.release_notes
                )
                print("[UpdateCheck] 信号已 emit")
            else:
                print("[UpdateCheck] 无可用更新（远端版本 ≤ 当前，或网络/解析失败，静默）")
        except Exception as e:
            print(f"[UpdateCheck] 线程异常: {e!r}")


class DropArea(QLabel):
    def __init__(self, on_images):
        super().__init__("拖入一张或多张图片 / PDF，或点击此处选择文件\n(支持批量发票，PDF 需含文本层)")
        self.setAlignment(Qt.AlignCenter)
        self.setAcceptDrops(True)
        self.on_images = on_images
        self.setMinimumHeight(140)
        self.setStyleSheet(
            "border: 2px dashed #B8C2CC; border-radius: 10px; "
            "background-color: #FFFFFF; color: #64748B; font-size: 14px; padding: 20px;"
        )

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls() or e.mimeData().hasImage():
            self.setStyleSheet(
                "border: 2px dashed #2563EB; border-radius: 10px; "
                "background-color: #EFF6FF; color: #1D4ED8; font-size: 14px; padding: 20px;"
            )
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        self.setStyleSheet(
            "border: 2px dashed #B8C2CC; border-radius: 10px; "
            "background-color: #FFFFFF; color: #64748B; font-size: 14px; padding: 20px;"
        )

    def dropEvent(self, e):
        self.setStyleSheet(
            "border: 2px dashed #B8C2CC; border-radius: 10px; "
            "background-color: #FFFFFF; color: #64748B; font-size: 14px; padding: 20px;"
        )
        paths = []
        if e.mimeData().hasImage():
            self.on_images(["clipboard"])
        elif e.mimeData().hasUrls():
            for url in e.mimeData().urls():
                if url.isLocalFile():
                    ext = os.path.splitext(url.toLocalFile())[1].lower()
                    if ext in ALL_EXTS:
                        paths.append(url.toLocalFile())
            if paths:
                self.on_images(paths)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            paths, _ = QFileDialog.getOpenFileNames(
                self, "选择文件(可多选)", "", FILE_DIALOG_FILTER
            )
            if paths:
                self.on_images(paths)


class HelpDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("水果票据 - 使用说明")
        self.resize(620, 600)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)

        text = QTextEdit()
        text.setReadOnly(True)
        text.setHtml(f"""
        <h2 style="color:#1F2937;">🍎 水果票据 v{CURRENT_VERSION} 使用说明</h2>

        <p><b>1. 快速截图与识别</b><br>
        • 使用系统截图快捷键 <code>Win + Shift + S</code> 框选发票后，回到本软件按 <code>Ctrl + V</code> 粘贴；<br>
        • 或直接拖拽本地图片 / PDF 到左侧区域；<br>
        • 全局快捷键 <code>Ctrl + Shift + O</code> 可随时呼出窗口并读取剪贴板截图。</p>

        <p><b>2. PDF 电子发票直读（v1.2.0 新增）</b><br>
        • 拖入含文本层的电子发票 PDF（如全电发票），毫秒级直读，准确率极高；<br>
        • 扫描件 PDF（无文本层）无法直读，会提示“请截图识别”，请用截图/图片方式；<br>
        • 加密 PDF 或受单位文档加密系统保护的文件会提示具体原因；<br>
        • 若单位安装了亿赛通 E-SafeNet / 绿盾 / IP-Guard 等透明加密系统，未加白的 FruitInvoice.exe 读到的是密文，
        请让 IT 将 FruitInvoice.exe 加入受信任进程，或先用白名单程序另存为明文 PDF 再拖入；<br>
        • 队列中 PDF 文件名前带 📄 图标，便于区分；<br>
        • 全 PDF 批次不需要等待 OCR 引擎加载，直接进识别进度；<br>
        • 双击表格中的 PDF 行可在软件内预览（支持翻页），点“用系统阅读器打开”可跳转外部程序。</p>

        <p><b>3. 批量识别与重识别（v1.2.0 新增）</b><br>
        • 拖入多张图片/PDF 后点击“开始批量识别”，进度条显示引擎加载及识别进度；<br>
        • 识别完成后可一键复制为 CSV / Markdown / 纯文本，或直接“导出为 Excel”；<br>
        • 表格支持点击表头排序；除文件名外，双击单元格可直接修改错误内容；<br>
        • <b>右键表格行</b>可“重新识别此行”或“批量重试所有失败/低置信度行”；<br>
        • 重识别仅更新当前表格，<b>不修改历史台账</b>（如需更新台账，请到历史面板删除旧记录后重新识别）。</p>

        <p><b>4. 重复发票预警</b><br>
        • 黄色高亮：当前批次内发票号码重复；<br>
        • 浅红色高亮：与本地历史库中已识别过的发票号码重复（跨批次防重）；<br>
        • 历史记录保存在本地 <code>%AppData%/FruitInvoice/data.db</code>，可在“历史记录”面板搜索、清理、导出。</p>

        <p><b>5. 自动更新与隐私</b><br>
        启动后 2 秒内会静默 GET 一次公共仓库的 <code>version.json</code>，仅携带
        <code>User-Agent: FruitInvoice/{CURRENT_VERSION}</code>，不包含任何用户数据；
        超时/断网静默忽略，不弹窗。可在此处关闭自动检查。<br>
        发现新版本时状态栏右下角会出现可点击链接；点击后打开浏览器前往下载页。</p>

        <p><b>6. 为什么杀毒软件可能误报？</b><br>
        本软件使用 PyInstaller 打包，并内置 RapidOCR 离线模型与大量 C++ 动态链接库（.dll），
        部分杀毒软件可能对未签名独立程序产生误报。本软件无任何恶意代码，可断网运行验证；<br>
        如被拦截，请添加到信任区/白名单。</p>

        <p><b>7. 离线隐私声明</b><br>
        所有图片识别、PDF 解析、结构化提取、历史记录均在您的电脑本地完成，不上传任何图片、文字或个人信息；<br>
        除启动时静默检查版本更新外（仅 GET 公共仓库版本信息，不携带任何用户数据），软件无需联网。</p>

        <p><b>8. 已知限制</b><br>
        • 扫描件 PDF（无文本层）暂不支持自动 OCR 回退，请截图识别；<br>
        • OFD 格式暂不支持，请先转换为 PDF 或截图识别；<br>
        • 若单位安装了文档加密/防泄漏系统（如亿赛通 E-SafeNet、绿盾、IP-Guard 等），
        未加白的 FruitInvoice.exe 读到的是密文，PDF 识别会失败。请让 IT 把 FruitInvoice.exe 加入加密系统受信任进程，
        或先手动解密为明文 PDF 再拖入，也可改用截图识别。</p>

        <p style="color:#64748B;">项目地址：<a href="{GITCODE_REPO_URL}">{GITCODE_REPO_URL}</a></p>
        """)
        layout.addWidget(text, 1)

        self.auto_update_checkbox = QCheckBox("启动时自动检查更新")
        self.auto_update_checkbox.setChecked(settings.get("auto_check_update", True))
        self.auto_update_checkbox.toggled.connect(self._on_auto_check_toggled)

        self.btn_check_update = QPushButton("立即检查更新")
        self.btn_check_update.clicked.connect(self._manual_check_update)

        btn_close = QPushButton("知道了")
        btn_close.setObjectName("PrimaryBtn")
        btn_close.clicked.connect(self.accept)

        bottom = QHBoxLayout()
        bottom.setSpacing(8)
        bottom.addWidget(self.auto_update_checkbox)
        bottom.addStretch()
        bottom.addWidget(self.btn_check_update)
        bottom.addWidget(btn_close)
        layout.addLayout(bottom)

    def _on_auto_check_toggled(self, checked: bool):
        settings.set_value("auto_check_update", bool(checked))

    def _manual_check_update(self):
        self.btn_check_update.setEnabled(False)
        self.btn_check_update.setText("检查中...")
        QApplication.processEvents()
        try:
            info = check_for_update(CURRENT_VERSION)
            if info:
                ret = QMessageBox.question(
                    self,
                    "发现新版本",
                    f"发现新版本 v{info.version}（当前 v{CURRENT_VERSION}）\n\n"
                    f"{info.release_notes or '无更新说明'}\n\n"
                    f"是否打开下载页面？",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.Yes,
                )
                if ret == QMessageBox.Yes:
                    QDesktopServices.openUrl(QUrl(info.download_url))
            else:
                QMessageBox.information(
                    self, "检查完成",
                    f"当前已是最新版本 v{CURRENT_VERSION}",
                )
        finally:
            self.btn_check_update.setEnabled(True)
            self.btn_check_update.setText("立即检查更新")


class HistoryDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("历史识别台账")
        self.resize(1080, 660)
        self.records = []
        self.init_ui()
        self.load_data()

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        search_bar = QHBoxLayout()
        search_bar.setSpacing(8)
        self.inp_no = QLineEdit()
        self.inp_no.setPlaceholderText("发票号码/单号")
        self.inp_date = QLineEdit()
        self.inp_date.setPlaceholderText("日期(如 2023-09 / 2023年09月)")
        self.inp_amount = QLineEdit()
        self.inp_amount.setPlaceholderText("金额(如 2790)")

        btn_search = QPushButton("搜索")
        btn_search.clicked.connect(self.load_data)
        btn_reset = QPushButton("重置")
        btn_reset.clicked.connect(self.reset_search)

        search_bar.addWidget(QLabel("发票号:"))
        search_bar.addWidget(self.inp_no)
        search_bar.addWidget(QLabel("日期:"))
        search_bar.addWidget(self.inp_date)
        search_bar.addWidget(QLabel("金额:"))
        search_bar.addWidget(self.inp_amount)
        search_bar.addWidget(btn_search)
        search_bar.addWidget(btn_reset)
        layout.addLayout(search_bar)

        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.headers = ["ID", "识别时间", "发票号码", "开票日期", "金额", "税号", "明细/备注", "文件名"]
        self.table.setColumnCount(len(self.headers))
        self.table.setHorizontalHeaderLabels(self.headers)
        self.table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.table, 1)

        self.lbl_count = QLabel("")
        layout.addWidget(self.lbl_count)

        bottom_bar = QHBoxLayout()
        bottom_bar.setSpacing(8)
        btn_export = QPushButton("导出当前结果为 Excel")
        btn_export.setObjectName("ExportBtn")
        btn_export.clicked.connect(self.export_excel)

        self.spin_days = QSpinBox()
        self.spin_days.setRange(1, 3650)
        self.spin_days.setValue(90)
        self.spin_days.setFixedWidth(86)

        btn_clean = QPushButton("清理早于 N 天")
        btn_clean.clicked.connect(self.cleanup_days)

        btn_delete = QPushButton("删除选中行")
        btn_delete.clicked.connect(self.delete_selected)

        btn_clear_all = QPushButton("清空全部历史")
        btn_clear_all.clicked.connect(self.clear_all)

        btn_close = QPushButton("关闭")
        btn_close.clicked.connect(self.accept)

        bottom_bar.addWidget(btn_export)
        bottom_bar.addStretch()
        bottom_bar.addWidget(QLabel("清理早于"))
        bottom_bar.addWidget(self.spin_days)
        bottom_bar.addWidget(QLabel("天:"))
        bottom_bar.addWidget(btn_clean)
        bottom_bar.addWidget(btn_delete)
        bottom_bar.addWidget(btn_clear_all)
        bottom_bar.addWidget(btn_close)
        layout.addLayout(bottom_bar)

    def reset_search(self):
        self.inp_no.clear()
        self.inp_date.clear()
        self.inp_amount.clear()
        self.load_data()

    def load_data(self):
        self.records = db.search_records(
            invoice_no=self.inp_no.text(),
            date_str=self.inp_date.text(),
            amount_str=self.inp_amount.text(),
            limit=2000,
        )
        self.table.setRowCount(len(self.records))
        for i, rec in enumerate(self.records):
            values = [
                rec.get("id", ""),
                rec.get("recognized_at", ""),
                rec.get("invoice_no", ""),
                rec.get("invoice_date", ""),
                rec.get("amount_str", ""),
                rec.get("tax_no", ""),
                rec.get("details", ""),
                rec.get("filename", ""),
            ]
            for j, val in enumerate(values):
                self.table.setItem(i, j, QTableWidgetItem(str(val)))
        self.table.resizeColumnsToContents()
        detail_col = self.headers.index("明细/备注")
        if self.table.columnWidth(detail_col) > 260:
            self.table.setColumnWidth(detail_col, 260)
        total = db.get_count()
        self.lbl_count.setText(
            f"当前查询显示 {len(self.records)} 条（最多显示前 2000 条），数据库总记录数：{total}"
        )

    def export_excel(self):
        if not self.records:
            QMessageBox.information(self, "提示", "当前没有可导出的记录")
            return
        file_path, _ = QFileDialog.getSaveFileName(
            self, "导出历史台账", "历史发票台账.xlsx", "Excel 文件 (*.xlsx)"
        )
        if not file_path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "历史台账"
            export_headers = [
                "ID", "识别时间", "发票号码", "开票日期", "金额",
                "税号", "明细/备注", "文件名", "图片路径"
            ]
            ws.append(export_headers)

            header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border

            for rec in self.records:
                ws.append([
                    rec.get("id", ""),
                    rec.get("recognized_at", ""),
                    rec.get("invoice_no", ""),
                    rec.get("invoice_date", ""),
                    rec.get("amount_str", ""),
                    rec.get("tax_no", ""),
                    rec.get("details", ""),
                    rec.get("filename", ""),
                    rec.get("image_path", ""),
                ])
                for cell in ws[ws.max_row]:
                    cell.border = border

            for col in ws.columns:
                max_len = max((len(str(c.value)) for c in col if c.value is not None), default=8)
                col_letter = col[0].column_letter
                ws.column_dimensions[col_letter].width = min((max_len + 2) * 1.2, 40)

            wb.save(file_path)
            QMessageBox.information(self, "成功", f"已导出至：\n{file_path}")
        except Exception as e:
            QMessageBox.critical(self, "导出失败", str(e))

    def cleanup_days(self):
        days = self.spin_days.value()
        if QMessageBox.question(
            self, "确认清理", f"确定清理 {days} 天前的历史记录吗？此操作不可恢复。"
        ) != QMessageBox.Yes:
            return
        deleted = db.cleanup_older_than(days, auto=False)
        QMessageBox.information(self, "完成", f"已清理 {deleted} 条历史记录。")
        self.load_data()

    def delete_selected(self):
        rows = sorted({item.row() for item in self.table.selectedItems()}, reverse=True)
        if not rows:
            QMessageBox.information(self, "提示", "请先选中要删除的行")
            return
        if QMessageBox.question(
            self, "确认删除", f"确定删除选中的 {len(rows)} 条记录吗？"
        ) != QMessageBox.Yes:
            return
        ids = []
        for r in rows:
            id_item = self.table.item(r, 0)
            if id_item:
                try:
                    ids.append(int(id_item.text()))
                except ValueError:
                    pass
        deleted = db.delete_records_by_ids(ids)
        QMessageBox.information(self, "完成", f"已删除 {deleted} 条记录。")
        self.load_data()

    def clear_all(self):
        if QMessageBox.warning(
            self, "危险操作", "确定清空全部历史记录吗？此操作不可恢复！",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        ) != QMessageBox.Yes:
            return
        deleted = db.cleanup_all()
        QMessageBox.information(self, "完成", f"已清空 {deleted} 条历史记录。")
        self.load_data()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"水果票据 - 批量版 (Fruit Invoice v{CURRENT_VERSION})")
        self.resize(1180, 820)

        self.image_queue = []
        self.batch_results = []

        self.executor = ThreadPoolExecutor(max_workers=2)
        self.workers = []
        self.results_dict = {}
        self.processed_invoices = set()
        self.total_tasks = 0
        self.completed_tasks = 0

        # v1.2.0 新增：批量与重识别状态标志
        self._batch_running = False
        self._re_recognizing = 0

        self.db_enabled = False
        try:
            db.init_db()
            self.db_enabled = True
        except Exception as e:
            print("数据库初始化失败，已禁用历史记录功能:", e)
            self.db_enabled = False

        self.init_ui()
        self.init_tray()
        self.init_hotkey()
        self.init_update_ui()
        self.start_background_preload()
        self.schedule_update_check()

        if not self.db_enabled:
            self.statusBar().showMessage(
                "⚠️ 本地数据库初始化失败，历史记录功能已禁用（识别与导出不受影响）",
                10000
            )

    def start_background_preload(self):
        self.preload_thread = QThread(self)
        self.preload_worker = PreloadWorker()
        self.preload_worker.moveToThread(self.preload_thread)

        self.preload_thread.started.connect(self.preload_worker.run)
        self.preload_worker.finished.connect(self.preload_thread.quit)
        self.preload_worker.finished.connect(self.preload_worker.deleteLater)
        self.preload_thread.finished.connect(self.preload_thread.deleteLater)

        self.preload_thread.start()

    # ================= 自动更新检测 =================
    def init_update_ui(self):
        """状态栏右侧永久更新提示 Label（初始隐藏，发现新版才显示）"""
        self._latest_update_url = GITCODE_REPO_URL + "/releases"
        self.update_label = QLabel("")
        self.update_label.setVisible(False)
        self.update_label.setStyleSheet(
            "color: #2563EB; text-decoration: underline; padding: 0 6px;"
        )
        self.update_label.setCursor(Qt.PointingHandCursor)
        self.update_label.mousePressEvent = self._on_update_label_clicked
        self.statusBar().addPermanentWidget(self.update_label)

    def _on_update_label_clicked(self, event):
        QDesktopServices.openUrl(QUrl(self._latest_update_url))

    def schedule_update_check(self):
        """延迟 2 秒启动，避免阻塞首屏；使用显式 QTimer 保存到 self"""
        auto = settings.get("auto_check_update", True)
        print(f"[UpdateCheck] auto_check_update={auto}，settings 路径={settings.get_settings_path()}")
        if not auto:
            print("[UpdateCheck] 自动检查已在设置中关闭，跳过")
            return
        self._update_timer = QTimer(self)
        self._update_timer.setSingleShot(True)
        self._update_timer.setInterval(2000)
        self._update_timer.timeout.connect(self.start_update_check)
        self._update_timer.start()
        print("[UpdateCheck] 已安排 2 秒后自动检查更新")

    def start_update_check(self):
        self.update_thread = UpdateCheckThread(CURRENT_VERSION, self)
        self.update_thread.update_available.connect(self.on_update_check_result)
        self.update_thread.finished.connect(self.update_thread.deleteLater)
        self.update_thread.start()

    def on_update_check_result(self, version, download_url, release_notes):
        print(f"[UpdateCheck] 主线程收到更新信号：v{version}")
        self._latest_update_url = download_url or (GITCODE_REPO_URL + "/releases")

        self.update_label.setText(f"✨ 发现新版本 v{version}（当前 v{CURRENT_VERSION}）")
        self.update_label.setToolTip(
            f"点击前往下载\n{release_notes}" if release_notes else "点击前往下载"
        )
        self.update_label.setVisible(True)
        self.update_label.show()

        try:
            self.tray_icon.showMessage(
                "✨ 发现新版本",
                f"水果票据 v{version} 已发布（当前 v{CURRENT_VERSION}）\n"
                f"点击状态栏右下角链接前往下载",
                QSystemTrayIcon.Information,
                6000,
            )
        except Exception as e:
            print(f"[UpdateCheck] tray_icon.showMessage 失败: {e!r}")

        self.statusBar().showMessage(
            f"✨ 发现新版本 v{version}（当前 v{CURRENT_VERSION}），点击右下角链接前往下载",
            8000,
        )

    # ================= 主界面 =================
    def init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(16, 16, 16, 12)
        root.setSpacing(12)

        bar = QHBoxLayout()
        bar.setSpacing(8)

        self.btn_paste = QPushButton("粘贴截图")
        self.btn_paste.clicked.connect(self.paste_from_clipboard)
        self.btn_load = QPushButton("添加文件")
        self.btn_load.clicked.connect(self.load_files)
        self.btn_clear = QPushButton("清空列表")
        self.btn_clear.clicked.connect(self.clear_all)

        self.btn_ocr = QPushButton("开始批量识别")
        self.btn_ocr.setObjectName("PrimaryBtn")
        self.btn_ocr.clicked.connect(self.start_batch_ocr)
        self.btn_ocr.setEnabled(False)

        self.btn_history = QPushButton("历史记录")
        self.btn_history.clicked.connect(self.open_history)

        self.btn_help = QPushButton("?")
        self.btn_help.setObjectName("HelpBtn")
        self.btn_help.setToolTip("使用说明")
        self.btn_help.clicked.connect(self.open_help)

        bar.addWidget(self.btn_paste)
        bar.addWidget(self.btn_load)
        bar.addWidget(self.btn_clear)
        bar.addWidget(self.btn_ocr)
        bar.addStretch()
        bar.addWidget(self.btn_history)
        bar.addWidget(self.btn_help)
        root.addLayout(bar)

        progress_layout = QHBoxLayout()
        progress_layout.setSpacing(10)

        self.lbl_status = QLabel("")
        self.lbl_status.setVisible(False)

        self.progress_bar = QProgressBar()
        self.progress_bar.setAlignment(Qt.AlignCenter)
        self.progress_bar.setFormat("")
        self.progress_bar.setVisible(False)

        progress_layout.addWidget(self.lbl_status)
        progress_layout.addWidget(self.progress_bar, 1)
        root.addLayout(progress_layout)

        splitter = QSplitter(Qt.Horizontal)

        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_layout.setSpacing(8)

        self.drop = DropArea(self.add_images_to_queue)
        left_layout.addWidget(self.drop, 1)

        self.list_queue = QListWidget()
        left_layout.addWidget(QLabel("待识别队列："))
        left_layout.addWidget(self.list_queue, 2)

        del_action = QAction(self)
        del_action.setShortcut(QKeySequence.Delete)
        del_action.triggered.connect(self.remove_selected_from_queue)
        self.list_queue.addAction(del_action)

        splitter.addWidget(left_widget)

        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(8)

        out_bar = QHBoxLayout()
        out_bar.setSpacing(8)
        out_bar.setAlignment(Qt.AlignVCenter)

        self.lbl_fmt = QLabel("导出格式：")
        self.fmt = QComboBox()
        self.fmt.addItems(["CSV (Excel友好)", "Markdown 表格", "纯文本"])
        self.fmt.setMinimumWidth(160)
        self.fmt.currentIndexChanged.connect(self.refresh_preview)

        self.btn_copy = QPushButton("一键复制结果")
        self.btn_copy.setObjectName("CopyBtn")
        self.btn_copy.clicked.connect(self.copy_result)
        self.btn_copy.setEnabled(False)

        self.btn_export = QPushButton("导出为 Excel")
        self.btn_export.setObjectName("ExportBtn")
        self.btn_export.clicked.connect(self.export_to_excel)
        self.btn_export.setEnabled(False)

        out_bar.addWidget(self.lbl_fmt)
        out_bar.addWidget(self.fmt)
        out_bar.addStretch()
        out_bar.addWidget(self.btn_export)
        out_bar.addWidget(self.btn_copy)
        right_layout.addLayout(out_bar)

        self.table = QTableWidget()
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked
            | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.SelectedClicked
        )
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.table.horizontalHeader().setSectionsClickable(True)
        self.table.itemDoubleClicked.connect(self.show_original_image)
        self.table.itemChanged.connect(self.on_item_changed)
        # v1.2.0 新增：右键菜单
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_table_context_menu)
        right_layout.addWidget(self.table, 1)

        self.text_preview = QTextEdit()
        self.text_preview.setReadOnly(True)
        self.text_preview.setVisible(False)
        right_layout.addWidget(self.text_preview, 1)

        splitter.addWidget(right_widget)
        splitter.setSizes([310, 870])
        root.addWidget(splitter, 1)

        paste_act = QAction(self)
        paste_act.setShortcut(QKeySequence.Paste)
        paste_act.triggered.connect(self.paste_from_clipboard)
        self.addAction(paste_act)

    def init_tray(self):
        self.tray_icon = QSystemTrayIcon(self)
        icon_path = get_resource_path("app.ico")
        if os.path.exists(icon_path):
            self.tray_icon.setIcon(QIcon(icon_path))
        else:
            self.tray_icon.setIcon(self.style().standardIcon(QStyle.StandardPixmap.SP_ComputerIcon))

        tray_menu = QMenu()
        show_action = QAction("显示窗口", self)
        show_action.triggered.connect(self.showNormal)
        quit_action = QAction("退出", self)
        quit_action.triggered.connect(QApplication.instance().quit)
        tray_menu.addAction(show_action)
        tray_menu.addSeparator()
        tray_menu.addAction(quit_action)
        self.tray_icon.setContextMenu(tray_menu)
        self.tray_icon.show()

    def init_hotkey(self):
        self.hk_filter = HotkeyFilter(self.on_hotkey_triggered)
        QApplication.instance().installNativeEventFilter(self.hk_filter)
        if sys.platform == 'win32':
            ctypes.windll.user32.RegisterHotKey(None, 1, MOD_CONTROL | MOD_SHIFT, VK_O)

    def on_hotkey_triggered(self):
        self.showNormal()
        self.activateWindow()
        self.raise_()
        self.paste_from_clipboard()

    def closeEvent(self, event):
        # 等待更新检查线程结束
        t = getattr(self, "update_thread", None)
        if t is not None and t.isRunning():
            t.wait(3000)
        if self.tray_icon.isVisible():
            self.hide()
            self.tray_icon.showMessage(
                "水果票据",
                "已最小化到托盘，按 Ctrl+Shift+O 可快速呼出截图识别。",
                QSystemTrayIcon.Information,
                3000
            )
            event.ignore()
        else:
            event.accept()

    def cleanup(self):
        """程序真正退出时调用，关闭线程池，避免后台 worker 未回收"""
        try:
            self.executor.shutdown(wait=True, cancel_futures=True)
        except Exception:
            pass
        t = getattr(self, "update_thread", None)
        if t is not None and t.isRunning():
            try:
                t.wait(3000)
            except Exception:
                pass

    def open_help(self):
        dlg = HelpDialog(self)
        dlg.exec()

    def open_history(self):
        if not self.db_enabled:
            QMessageBox.warning(
                self,
                "历史记录不可用",
                "本地数据库初始化失败，历史记录功能已禁用。\n识别、复制与导出 Excel 不受影响。"
            )
            return
        try:
            dlg = HistoryDialog(self)
            dlg.exec()
        except Exception as e:
            self.db_enabled = False
            QMessageBox.warning(
                self,
                "历史记录不可用",
                f"读取历史数据库失败，已禁用历史功能。\n{e}"
            )

    # ================= 队列管理 =================
    def add_images_to_queue(self, paths):
        for p in paths:
            if p == "clipboard":
                img = QGuiApplication.clipboard().image()
                if not img.isNull():
                    tmp = Path.home() / f".ocr_paste_tmp_{uuid.uuid4().hex}.png"
                    img.save(str(tmp))
                    p = str(tmp)
                else:
                    QMessageBox.information(self, "提示", "剪贴板中没有图片")
                    continue

            if p not in self.image_queue:
                self.image_queue.append(p)
                ext = os.path.splitext(p)[1].lower()
                basename = os.path.basename(p)
                display_name = f"📄 {basename}" if ext == ".pdf" else basename
                item = QListWidgetItem(display_name)
                item.setData(Qt.UserRole, p)
                self.list_queue.addItem(item)

        self.btn_ocr.setEnabled(len(self.image_queue) > 0)
        if self.completed_tasks == 0 or self.completed_tasks == self.total_tasks:
            self.table.setRowCount(0)
            self.table.setColumnCount(0)
            self.btn_copy.setEnabled(False)
            self.btn_export.setEnabled(False)

    def remove_selected_from_queue(self):
        for item in self.list_queue.selectedItems():
            row = self.list_queue.row(item)
            path = item.data(Qt.UserRole)
            self.list_queue.takeItem(row)
            if path in self.image_queue:
                self.image_queue.remove(path)
        self.btn_ocr.setEnabled(len(self.image_queue) > 0)

    def clear_all(self):
        self.image_queue.clear()
        self.list_queue.clear()
        self.batch_results.clear()
        self.table.setRowCount(0)
        self.table.setColumnCount(0)
        self.text_preview.clear()
        self.btn_ocr.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.btn_export.setEnabled(False)
        self.progress_bar.setVisible(False)
        self.lbl_status.setVisible(False)

    def paste_from_clipboard(self):
        self.add_images_to_queue(["clipboard"])

    def load_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择文件(可多选)", "", FILE_DIALOG_FILTER
        )
        if paths:
            self.add_images_to_queue(paths)

    # ================= 文件名展示辅助 =================
    @staticmethod
    def _display_filename(img_path: str, is_low_conf: bool = False, is_failed: bool = False) -> str:
        basename = os.path.basename(img_path)
        is_pdf = img_path.lower().endswith(".pdf")
        if is_failed:
            return f"⚠️ 📄 {basename}" if is_pdf else f"⚠️ {basename}"
        if is_pdf:
            return f"⚠️ 📄 {basename}" if is_low_conf else f"📄 {basename}"
        return f"⚠️ {basename}" if is_low_conf else basename

    # ================= 批量识别 =================
    def start_batch_ocr(self):
        if not self.image_queue:
            return

        self._batch_running = True
        self.btn_ocr.setEnabled(False)
        self.btn_clear.setEnabled(False)
        self.btn_load.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.btn_export.setEnabled(False)
        # v1.2.0：批量识别期间禁用右键菜单，避免状态冲突
        self.table.setContextMenuPolicy(Qt.NoContextMenu)

        self.batch_results.clear()
        self.results_dict.clear()
        self.processed_invoices.clear()
        self.list_queue.clearSelection()

        self.table.blockSignals(True)
        self.table.setSortingEnabled(False)
        self.table.setColumnCount(len(BATCH_HEADERS))
        self.table.setHorizontalHeaderLabels(BATCH_HEADERS)
        self.table.setRowCount(0)
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.table.blockSignals(False)

        self.total_tasks = len(self.image_queue)
        self.completed_tasks = 0

        # 全 PDF 批次不需要等 OCR 引擎加载
        all_pdf = all(p.lower().endswith(".pdf") for p in self.image_queue)
        if all_pdf or OCRWorker._ocr_instance is not None:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setText(f"正在识别 0 / {self.total_tasks} ...")
            self.lbl_status.setStyleSheet("color: #2563EB; font-weight: bold; font-size: 13px;")
        else:
            self.progress_bar.setRange(0, 0)
            self.lbl_status.setText("⚡ 引擎正在加载中，请耐心等待...")
            self.lbl_status.setStyleSheet("color: #D97706; font-weight: bold; font-size: 13px;")

        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(True)
        self.lbl_status.setVisible(True)

        self.workers.clear()
        self.statusBar().showMessage(f"正在分配多线程任务 (共 {self.total_tasks} 个)...")

        for index, img_path in enumerate(self.image_queue):
            if img_path.lower().endswith(".pdf"):
                worker = PDFWorker(img_path, index)
            else:
                worker = OCRWorker(img_path, index)
            worker.finished.connect(self.on_single_ocr_done)
            worker.error.connect(self.on_single_ocr_error)
            self.workers.append(worker)
            self.executor.submit(worker.run)

    def on_single_ocr_done(self, raw_result):
        index = raw_result.get("index", 0)
        img_path = self.image_queue[index]
        filename = os.path.basename(img_path)
        source = raw_result.get("source", "ocr")

        pairs = structure_text(raw_result["data"])
        row_data = [filename]

        # PDF 文本层置信度满分，不标低置信度
        if source == "pdf_text":
            is_low_conf = False
        else:
            is_low_conf = raw_result.get("avg_score", 1.0) < 0.85

        row_data[0] = self._display_filename(img_path, is_low_conf=is_low_conf)

        pair_dict = dict(pairs)
        for header in BATCH_HEADERS[1:-1]:
            row_data.append(pair_dict.get(header, ""))

        other_items = [f"{k}:{v}" for k, v in pairs if k not in BATCH_HEADERS[1:-1]]
        row_data.append("; ".join(other_items))

        invoice_no_raw = pair_dict.get("发票号码/单号", "")
        clean_no = invoice_no_raw.replace(" [⚠️长度异常]", "").strip()

        is_batch_dup = False
        is_hist_dup = False

        if clean_no and clean_no != "识别失败":
            if clean_no in self.processed_invoices:
                is_batch_dup = True
            else:
                self.processed_invoices.add(clean_no)
                if self.db_enabled:
                    try:
                        is_hist_dup = db.exists_invoice(clean_no)
                    except Exception as e:
                        print("历史查重失败，已禁用历史功能:", e)
                        self.db_enabled = False
                        is_hist_dup = False
                    else:
                        if is_hist_dup:
                            self.statusBar().showMessage(
                                f"⚠️ 发现历史重复报销发票：{clean_no}", 5000
                            )

        if self.db_enabled:
            try:
                db.insert_invoice(
                    invoice_no=clean_no,
                    invoice_date=pair_dict.get("开票日期", ""),
                    amount_str=pair_dict.get("金额", ""),
                    tax_no=pair_dict.get("税号", ""),
                    details=pair_dict.get("明细/备注", ""),
                    filename=filename,
                    image_path=img_path,
                    is_low_conf=is_low_conf,
                )
            except Exception as e:
                print("写入历史数据库失败，已禁用历史功能:", e)
                self.db_enabled = False

        is_duplicate = is_batch_dup or is_hist_dup
        self.results_dict[index] = (row_data, is_low_conf, is_duplicate, is_hist_dup, img_path)

        self.completed_tasks += 1

        if self.progress_bar.maximum() == 0:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setStyleSheet("color: #2563EB; font-weight: bold; font-size: 13px;")
            self.statusBar().showMessage("AI 引擎加载完毕，正在高速识别...")

        self.lbl_status.setText(f"正在识别 {self.completed_tasks} / {self.total_tasks} ...")
        self.progress_bar.setValue(self.completed_tasks)

        if self.completed_tasks == self.total_tasks:
            self.on_batch_finished()

    def on_single_ocr_error(self, msg, index):
        img_path = self.image_queue[index]
        display_name = self._display_filename(img_path, is_failed=True)
        self.results_dict[index] = (
            [display_name, "识别失败", "", "", "", "", msg],
            True,
            False,
            False,
            img_path,
        )

        self.completed_tasks += 1

        if self.progress_bar.maximum() == 0:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setStyleSheet("color: #2563EB; font-weight: bold; font-size: 13px;")

        self.lbl_status.setText(f"正在识别 {self.completed_tasks} / {self.total_tasks} ...")
        self.progress_bar.setValue(self.completed_tasks)

        if self.completed_tasks == self.total_tasks:
            self.on_batch_finished()

    def on_batch_finished(self):
        self._batch_running = False
        # v1.2.0：恢复右键菜单
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.statusBar().showMessage("批量识别完成！", 5000)
        self.btn_ocr.setEnabled(True)
        self.btn_clear.setEnabled(True)
        self.btn_load.setEnabled(True)
        self.btn_copy.setEnabled(True)
        self.btn_export.setEnabled(True)
        self.progress_bar.setVisible(False)
        self.lbl_status.setVisible(False)

        for i in range(self.total_tasks):
            if i in self.results_dict:
                self.batch_results.append(self.results_dict[i])

        self.refresh_preview()

        hist_dups = sum(1 for r in self.batch_results if r[3])
        batch_dups = sum(1 for r in self.batch_results if r[2] and not r[3])
        if hist_dups > 0 or batch_dups > 0:
            parts = []
            if hist_dups > 0:
                parts.append(f"{hist_dups} 张历史重复报销发票（浅红色高亮）")
            if batch_dups > 0:
                parts.append(f"{batch_dups} 张本次批次内重复发票（浅黄色高亮）")
            QMessageBox.warning(
                self,
                "重复发票警告",
                "发现 " + "，".join(parts) + "！\n请在表格中核对高亮行。",
            )

    def refresh_preview(self):
        if not self.batch_results:
            return

        self.table.setVisible(True)
        self.text_preview.setVisible(False)

        self.table.blockSignals(True)
        self.table.setSortingEnabled(False)
        self.table.clearContents()
        self.table.setColumnCount(len(BATCH_HEADERS))
        self.table.setHorizontalHeaderLabels(BATCH_HEADERS)
        self.table.setRowCount(len(self.batch_results))

        for row_idx, (row, is_low_conf, is_duplicate, is_hist_dup, img_path) in enumerate(self.batch_results):
            for j, cell in enumerate(row):
                if BATCH_HEADERS[j] == "金额":
                    item = SortableTableWidgetItem(str(cell), parse_amount_sort_key(cell))
                elif BATCH_HEADERS[j] == "开票日期":
                    item = SortableTableWidgetItem(str(cell), parse_date_sort_key(cell))
                else:
                    item = SortableTableWidgetItem(str(cell), str(cell))

                if is_hist_dup:
                    item.setBackground(QBrush(QColor("#FFCCCC")))
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                elif is_duplicate:
                    item.setBackground(QBrush(QColor("#FFF2CC")))
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)

                if is_low_conf:
                    item.setForeground(Qt.red)

                if j == 0:
                    item.setData(Qt.UserRole, img_path)
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)

                item.setData(Qt.UserRole + 1, row_idx)
                item.setData(Qt.UserRole + 2, j)
                self.table.setItem(row_idx, j, item)

        self.table.resizeColumnsToContents()
        detail_col_idx = BATCH_HEADERS.index("明细/备注")
        if self.table.columnWidth(detail_col_idx) > 250:
            self.table.setColumnWidth(detail_col_idx, 250)

        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.table.blockSignals(False)

        self.btn_copy.setEnabled(True)
        self.btn_export.setEnabled(True)

    def on_item_changed(self, item):
        col = item.column()
        idx = item.data(Qt.UserRole + 1)
        if idx is None or not (0 <= idx < len(self.batch_results)):
            return
        row_tuple = self.batch_results[idx]
        row_data = list(row_tuple[0])
        if col < len(row_data):
            row_data[col] = item.text().strip()
        self.batch_results[idx] = (
            row_data,
            row_tuple[1],
            row_tuple[2],
            row_tuple[3],
            row_tuple[4],
        )
        self.statusBar().showMessage("已手动修改单元格内容，复制/导出将使用修改后的值", 3000)

    def copy_result(self):
        import pyperclip
        mode = self.fmt.currentText()
        data_only = [row[0] for row in self.batch_results]

        if mode == "CSV (Excel友好)":
            text = to_csv([BATCH_HEADERS] + data_only)
        elif mode == "Markdown 表格":
            text = to_markdown([BATCH_HEADERS] + data_only)
        else:
            text = "\n".join("\t".join(str(c) for c in r) for r in [BATCH_HEADERS] + data_only)

        pyperclip.copy(text)
        self.statusBar().showMessage("已复制所有结果，可直接粘贴到 Excel / 飞书 / Notion", 4000)

    def export_to_excel(self):
        if not self.batch_results:
            return

        file_path, _ = QFileDialog.getSaveFileName(
            self, "导出为 Excel", "发票台账.xlsx", "Excel 文件 (*.xlsx)"
        )
        if not file_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "发票台账"

            ws.append(BATCH_HEADERS)
            header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border

            hist_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
            batch_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

            for row_data, is_low_conf, is_duplicate, is_hist_dup, _ in self.batch_results:
                ws.append(row_data)
                row_idx = ws.max_row
                for cell in ws[row_idx]:
                    cell.border = border
                    if is_hist_dup:
                        cell.fill = hist_fill
                    elif is_duplicate:
                        cell.fill = batch_fill
                    if is_low_conf:
                        cell.font = Font(color="FF0000")

            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except Exception:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[column].width = min(adjusted_width, 40)

            wb.save(file_path)
            self.statusBar().showMessage(f"已成功导出至：{file_path}", 5000)
        except Exception as e:
            QMessageBox.critical(self, "导出失败", f"写入 Excel 时发生错误：\n{str(e)}")

    # ================= v1.2.0 双击预览：图片 / PDF =================
    def show_original_image(self, item):
        if item.column() != 0:
            return

        img_path = item.data(Qt.UserRole)
        if not img_path or not os.path.exists(img_path):
            QMessageBox.warning(self, "错误", "未找到原始文件，可能已被移动或删除。")
            return

        # v1.2.0：PDF 在软件内预览（与图片一致）
        if img_path.lower().endswith(".pdf"):
            self._show_pdf_preview(img_path)
            return

        dialog = QDialog(self)
        dialog.setWindowTitle(f"查看原图 - {os.path.basename(img_path)}")
        dialog.resize(800, 600)

        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(12, 12, 12, 12)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        label = QLabel()
        pixmap = QPixmap(img_path)
        if not pixmap.isNull():
            if pixmap.width() > 760 or pixmap.height() > 560:
                pixmap = pixmap.scaled(760, 560, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            label.setPixmap(pixmap)

        label.setAlignment(Qt.AlignCenter)
        scroll.setWidget(label)
        layout.addWidget(scroll)
        dialog.exec()

    def _show_pdf_preview(self, pdf_path):
        """
        在软件内预览 PDF：第一页默认显示，支持翻页，可一键跳转系统阅读器。
        依赖 pypdfium2。
        """
        try:
            import pypdfium2 as pdfium
        except ImportError:
            QDesktopServices.openUrl(QUrl.fromLocalFile(pdf_path))
            return

        try:
            pdf = pdfium.PdfDocument(pdf_path)
            num_pages = len(pdf)
        except Exception as e:
            QMessageBox.warning(
                self, "错误",
                f"打开 PDF 失败：{e}\n\n"
                "如文件被单位文档加密系统（如亿赛通 E-SafeNet）透明加密，"
                "请先用白名单程序打开或让 IT 将 FruitInvoice.exe 加入受信任进程。"
            )
            return

        if num_pages == 0:
            try:
                pdf.close()
            except Exception:
                pass
            QMessageBox.warning(self, "错误", "PDF 没有页面")
            return

        dialog = QDialog(self)
        dialog.setWindowTitle(
            f"查看 PDF - {os.path.basename(pdf_path)}（共 {num_pages} 页）"
        )
        dialog.resize(920, 720)

        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        label = QLabel()
        label.setAlignment(Qt.AlignCenter)
        label.setStyleSheet("background-color: #F3F4F6;")
        scroll.setWidget(label)
        layout.addWidget(scroll, 1)

        nav = QHBoxLayout()
        nav.setSpacing(8)

        btn_prev = QPushButton("◀ 上一页")
        lbl_page = QLabel("")
        lbl_page.setAlignment(Qt.AlignCenter)
        lbl_page.setMinimumWidth(80)
        btn_next = QPushButton("下一页 ▶")
        btn_external = QPushButton("用系统阅读器打开")
        btn_external.setObjectName("PrimaryBtn")

        nav.addWidget(btn_prev)
        nav.addWidget(lbl_page, 1)
        nav.addWidget(btn_next)
        nav.addStretch()
        nav.addWidget(btn_external)
        layout.addLayout(nav)

        state = {"page": 0}

        def render_page(page_idx):
            try:
                page = pdf[page_idx]
                pil_image = page.render(scale=2).to_pil()
                if pil_image.mode != "RGB":
                    pil_image = pil_image.convert("RGB")
                raw = pil_image.tobytes("raw", "RGB")
                qimg = QImage(
                    raw,
                    pil_image.width,
                    pil_image.height,
                    pil_image.width * 3,
                    QImage.Format_RGB888,
                ).copy()
                pixmap = QPixmap.fromImage(qimg)

                max_width = 880
                if pixmap.width() > max_width:
                    pixmap = pixmap.scaledToWidth(max_width, Qt.SmoothTransformation)

                label.setPixmap(pixmap)
                label.adjustSize()

                state["page"] = page_idx
                lbl_page.setText(f"{page_idx + 1} / {num_pages}")
                btn_prev.setEnabled(page_idx > 0)
                btn_next.setEnabled(page_idx < num_pages - 1)
            except Exception as e:
                label.setText(f"渲染失败：{e}")
                label.adjustSize()

        def go_prev():
            if state["page"] > 0:
                render_page(state["page"] - 1)

        def go_next():
            if state["page"] < num_pages - 1:
                render_page(state["page"] + 1)

        btn_prev.clicked.connect(go_prev)
        btn_next.clicked.connect(go_next)
        btn_external.clicked.connect(
            lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(pdf_path))
        )

        render_page(0)

        try:
            dialog.exec()
        finally:
            try:
                pdf.close()
            except Exception:
                pass

    # ================= v1.2.0 右键菜单与单行重识别 =================
    def _show_table_context_menu(self, pos):
        if self.table.rowCount() == 0:
            return
        if self._batch_running or self._re_recognizing > 0:
            return

        item = self.table.itemAt(pos)
        if item is None:
            return
        self.table.selectRow(item.row())

        row0_item = self.table.item(item.row(), 0)

        menu = QMenu(self)
        act_re = QAction("🔄 重新识别此行", self)
        act_re.triggered.connect(self.re_recognize_selected)
        menu.addAction(act_re)

        act_re_all = QAction("🔄 批量重试所有失败/低置信度行", self)
        act_re_all.triggered.connect(self.re_recognize_all_failed)
        menu.addAction(act_re_all)

        menu.addSeparator()

        act_view = QAction("🖼 查看原图 / 打开文件", self)
        act_view.triggered.connect(
            lambda: self.show_original_image(row0_item) if row0_item else None
        )
        menu.addAction(act_view)

        menu.exec(self.table.viewport().mapToGlobal(pos))

    def _get_selected_row_info(self):
        """返回 (batch_results 索引, 文件路径)；排序后仍准确"""
        items = self.table.selectedItems()
        if not items:
            return None
        row = items[0].row()
        path_item = self.table.item(row, 0)
        if path_item is None:
            return None
        idx = path_item.data(Qt.UserRole + 1)
        img_path = path_item.data(Qt.UserRole)
        if idx is None or not (0 <= idx < len(self.batch_results)):
            return None
        return idx, img_path

    def _confirm_overwrite(self, idx):
        row_data = self.batch_results[idx][0]
        is_failed = "识别失败" in str(row_data[1])
        if is_failed:
            return True
        result = QMessageBox.question(
            self, "确认重识别",
            "重新识别将覆盖当前行所有内容（包括您的手动修改），是否继续？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes,
        )
        return result == QMessageBox.Yes

    def re_recognize_selected(self):
        if self._re_recognizing > 0:
            QMessageBox.information(self, "提示", "已有重识别任务在进行中，请稍候")
            return
        info = self._get_selected_row_info()
        if not info:
            QMessageBox.information(self, "提示", "请先在表格中选中要重识别的行")
            return
        idx, img_path = info
        if not self._confirm_overwrite(idx):
            return
        self._re_recognize_one(idx, img_path)

    def re_recognize_all_failed(self):
        if self._re_recognizing > 0:
            QMessageBox.information(self, "提示", "已有重识别任务在进行中，请稍候")
            return
        failed_indices = [
            idx for idx, r in enumerate(self.batch_results)
            if r[1] or "识别失败" in str(r[0][1])
        ]
        if not failed_indices:
            QMessageBox.information(self, "提示", "没有识别失败或低置信度的行")
            return
        result = QMessageBox.question(
            self, "批量重试",
            f"将对 {len(failed_indices)} 行重新识别，是否继续？\n\n"
            f"注意：重识别仅更新当前表格，不修改历史台账。",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes,
        )
        if result != QMessageBox.Yes:
            return
        for idx in failed_indices:
            img_path = self.batch_results[idx][4]
            self._re_recognize_one(idx, img_path, silent=True)

    def _re_recognize_one(self, idx, img_path, silent=False):
        if not img_path or not os.path.exists(img_path):
            if not silent:
                QMessageBox.warning(self, "错误", "原始文件不存在，无法重识别")
            return

        self._re_recognizing += 1
        if not silent:
            self.btn_ocr.setEnabled(False)
            self.btn_clear.setEnabled(False)
            self.btn_load.setEnabled(False)
            self.lbl_status.setText(f"正在重新识别：{os.path.basename(img_path)}")
            self.lbl_status.setStyleSheet("color: #2563EB; font-weight: bold; font-size: 13px;")
            self.lbl_status.setVisible(True)
            self.progress_bar.setRange(0, 0)
            self.progress_bar.setVisible(True)

        if img_path.lower().endswith(".pdf"):
            worker = PDFWorker(img_path, idx)
        else:
            worker = OCRWorker(img_path, idx)

        worker.finished.connect(partial(self._on_re_recognize_done, idx, silent))
        worker.error.connect(partial(self._on_re_recognize_error, idx, silent))
        self.workers.append(worker)
        self.executor.submit(worker.run)

    def _on_re_recognize_done(self, idx, silent, raw_result):
        try:
            self._merge_re_recognize_result(idx, raw_result)
            self._update_single_row(idx)
        except Exception as e:
            print(f"重识别合并失败: {e}")
        finally:
            self._re_recognizing -= 1
            if self._re_recognizing == 0:
                self._restore_buttons_after_re_recognize()
                if not silent:
                    self.progress_bar.setVisible(False)
                    self.lbl_status.setVisible(False)
                self.statusBar().showMessage("重新识别完成（不更新历史台账）", 4000)

    def _on_re_recognize_error(self, idx, silent, msg, _index):
        try:
            img_path = self.batch_results[idx][4]
            display_name = self._display_filename(img_path, is_failed=True)
            self.batch_results[idx] = (
                [display_name, "识别失败", "", "", "", "", msg],
                True,
                False,
                False,
                img_path,
            )
            self._update_single_row(idx)
        except Exception as e:
            print(f"重识别错误处理失败: {e}")
        finally:
            self._re_recognizing -= 1
            if self._re_recognizing == 0:
                self._restore_buttons_after_re_recognize()
                if not silent:
                    self.progress_bar.setVisible(False)
                    self.lbl_status.setVisible(False)

    def _merge_re_recognize_result(self, idx, raw_result):
        img_path = self.batch_results[idx][4]
        source = raw_result.get("source", "ocr")

        pairs = structure_text(raw_result["data"])
        row_data = [os.path.basename(img_path)]

        if source == "pdf_text":
            is_low_conf = False
        else:
            is_low_conf = raw_result.get("avg_score", 1.0) < 0.85

        row_data[0] = self._display_filename(img_path, is_low_conf=is_low_conf)

        pair_dict = dict(pairs)
        for header in BATCH_HEADERS[1:-1]:
            row_data.append(pair_dict.get(header, ""))
        other_items = [f"{k}:{v}" for k, v in pairs if k not in BATCH_HEADERS[1:-1]]
        row_data.append("; ".join(other_items))

        clean_no = pair_dict.get("发票号码/单号", "").replace(" [⚠️长度异常]", "").strip()

        # 历史台账不动：保持首次识别的状态
        is_hist_dup = self.batch_results[idx][3]

        # 批次内查重：与其他行比对（排除自身）
        is_batch_dup = False
        if clean_no and clean_no != "识别失败":
            for i, r in enumerate(self.batch_results):
                if i == idx:
                    continue
                other_no = str(r[0][1]).replace(" [⚠️长度异常]", "").strip()
                if other_no == clean_no:
                    is_batch_dup = True
                    break

        is_duplicate = is_batch_dup or is_hist_dup
        self.batch_results[idx] = (row_data, is_low_conf, is_duplicate, is_hist_dup, img_path)

    def _update_single_row(self, idx):
        """只刷新一行，不重建整表、不重置排序"""
        row_data, is_low_conf, is_duplicate, is_hist_dup, img_path = self.batch_results[idx]

        target_row = -1
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it and it.data(Qt.UserRole + 1) == idx:
                target_row = r
                break
        if target_row < 0:
            self.refresh_preview()
            return

        self.table.blockSignals(True)
        for j, cell in enumerate(row_data):
            if BATCH_HEADERS[j] == "金额":
                item = SortableTableWidgetItem(str(cell), parse_amount_sort_key(cell))
            elif BATCH_HEADERS[j] == "开票日期":
                item = SortableTableWidgetItem(str(cell), parse_date_sort_key(cell))
            else:
                item = SortableTableWidgetItem(str(cell), str(cell))

            if is_hist_dup:
                item.setBackground(QBrush(QColor("#FFCCCC")))
                f = item.font()
                f.setBold(True)
                item.setFont(f)
            elif is_duplicate:
                item.setBackground(QBrush(QColor("#FFF2CC")))
                f = item.font()
                f.setBold(True)
                item.setFont(f)

            if is_low_conf:
                item.setForeground(Qt.red)

            if j == 0:
                item.setData(Qt.UserRole, img_path)
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)

            item.setData(Qt.UserRole + 1, idx)
            item.setData(Qt.UserRole + 2, j)
            self.table.setItem(target_row, j, item)
        self.table.blockSignals(False)

    def _restore_buttons_after_re_recognize(self):
        self.btn_ocr.setEnabled(len(self.image_queue) > 0)
        self.btn_clear.setEnabled(True)
        self.btn_load.setEnabled(True)


def main():
    app = QApplication(sys.argv)

    # 统一 Fusion 风格，避免 Windows 原生主题覆盖 QSS
    app.setStyle("Fusion")

    # 生成干净的小箭头 PNG，替换 QSS 中占位符
    arrow_urls = build_arrow_icons()
    qss = (
        MODERN_QSS
        .replace("__ARROW_DOWN__", arrow_urls["down"])
        .replace("__ARROW_UP__", arrow_urls["up"])
    )
    app.setStyleSheet(qss)

    icon_path = get_resource_path("app.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    win = MainWindow()
    app.aboutToQuit.connect(win.cleanup)
    win.show()

    sys.exit(app.exec())


if __name__ == "__main__":
    main()