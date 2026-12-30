# ===== 必须在导入 PySide6 / cv2 / onnxruntime 之前设置 =====
import os
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")
os.environ.setdefault("KMP_DUPLICATE_LIB_OK", "TRUE")

try:
    import onnxruntime as _ort_preload  # noqa: F401
    print(f"[Preload] onnxruntime={_ort_preload.__version__}")
except Exception as _e:
    print(f"[Preload] onnxruntime 预加载失败: {_e!r}")

import sys
import re
import json
import time
import ctypes
import uuid
import tempfile
from ctypes import wintypes
from pathlib import Path
from datetime import datetime
from decimal import Decimal
from typing import NamedTuple, Optional
from concurrent.futures import ThreadPoolExecutor
from functools import partial

from PySide6.QtCore import (
    Qt, QAbstractNativeEventFilter, QThread, QObject, Signal, QPointF,
    QTimer, QUrl
)
from PySide6.QtGui import (
    QPixmap, QPixmapCache, QAction, QKeySequence, QGuiApplication, QIcon,
    QColor, QBrush, QImage, QPainter, QPen, QDesktopServices,
    QUndoStack, QUndoCommand
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem,
    QComboBox, QTextEdit, QFileDialog, QMessageBox, QAbstractItemView,
    QListWidget, QListWidgetItem, QSplitter, QSystemTrayIcon, QMenu,
    QProgressBar, QStyle, QDialog, QScrollArea, QLineEdit, QSpinBox,
    QHeaderView, QCheckBox, QInputDialog
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

import database as db
from ocr_worker import OCRWorker
from structurer import structure_text_detailed
from formats import to_markdown, to_csv
import settings
from updater import check_for_update
from pdf_worker import PDFWorker
from reimbursement import (
    classify_expense,
    to_chinese_capital,
    export_reimbursement,
    normalize_reimbursement_rows,
    CATEGORIES,
    TEMPLATES,
)

CURRENT_VERSION = "1.3.2"
GITCODE_REPO_URL = "https://gitcode.com/cstslqq/friut-invoice"

# ===================== v1.3.2 表头结构 =====================
BATCH_PAIR_HEADERS = [
    "发票号码/单号",
    "发票代码",
    "发票类型",
    "开票日期",
    "金额",
    "税号",
    "销方名称",
    "明细/备注",
]
CATEGORY_HEADER = "费用类别"
OTHER_HEADER = "其他字段"
REVIEW_HEADER = "复核状态"

BATCH_HEADERS = (
    ["文件名"] + BATCH_PAIR_HEADERS + [CATEGORY_HEADER, OTHER_HEADER, REVIEW_HEADER]
)
CATEGORY_COL = BATCH_HEADERS.index(CATEGORY_HEADER)
REVIEW_COL = BATCH_HEADERS.index(REVIEW_HEADER)

# 表头 → 数据库字段映射（用于单元格编辑回写）
HEADER_TO_DB_FIELD = {
    "发票号码/单号": "invoice_no",
    "发票代码": "invoice_code",
    "发票类型": "invoice_type",
    "开票日期": "invoice_date",
    "金额": "amount_str",
    "税号": "tax_no",
    "销方名称": "seller_name",
    "明细/备注": "details",
    "费用类别": "category",
    "复核状态": "review_status",
}

REVIEW_STATUSES = ("未复核", "已复核", "存疑")
REVIEW_CYCLE = {"未复核": "已复核", "已复核": "存疑", "存疑": "未复核"}

IMAGE_EXTS = ['.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif']
PDF_EXTS = ['.pdf']
ALL_EXTS = IMAGE_EXTS + PDF_EXTS
FILE_DIALOG_FILTER = "发票文件 (*.png *.jpg *.jpeg *.bmp *.tiff *.tif *.pdf)"

WM_HOTKEY = 0x0312
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
VK_O = 0x4F

COLUMN_WIDTHS_KEY = "table_column_widths"


class BatchRow(NamedTuple):
    data: list
    is_low_conf: bool
    is_duplicate: bool
    is_hist_dup: bool
    img_path: str
    review_status: str = "未复核"
    db_id: Optional[int] = None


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


def _calc_max_workers() -> int:
    """v1.3.2 P2：按 CPU 核数自适应 OCR 并发"""
    cpu = os.cpu_count() or 2
    if cpu <= 2:
        return 2
    if cpu <= 4:
        return 2
    if cpu <= 8:
        return 3
    return 4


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
    update_available = Signal(str, str, str)

    def __init__(self, current_version: str, parent=None):
        super().__init__(parent)
        self.current_version = current_version

    def run(self):
        try:
            info = check_for_update(self.current_version)
            if info:
                self.update_available.emit(
                    info.version, info.download_url, info.release_notes
                )
        except Exception as e:
            print(f"[UpdateCheck] 线程异常: {e!r}")


# ================= v1.3.2 U2：Undo 命令 =================
class CellEditCommand(QUndoCommand):
    def __init__(self, window, idx, col, old_value, new_value):
        super().__init__(f"编辑 {BATCH_HEADERS[col]}")
        self.window = window
        self.idx = idx
        self.col = col
        self.old_value = old_value
        self.new_value = new_value

    def redo(self):
        self.window._apply_cell_value(self.idx, self.col, self.new_value)

    def undo(self):
        self.window._apply_cell_value(self.idx, self.col, self.old_value)


class ReviewStatusCommand(QUndoCommand):
    def __init__(self, window, idx, old_status, new_status):
        super().__init__(f"复核状态 → {new_status}")
        self.window = window
        self.idx = idx
        self.old_status = old_status
        self.new_status = new_status

    def redo(self):
        self.window._apply_review_status(self.idx, self.new_status)

    def undo(self):
        self.window._apply_review_status(self.idx, self.old_status)


class DropArea(QLabel):
    def __init__(self, on_images):
        super().__init__(
            "拖入一张或多张图片 / PDF，或点击此处选择文件\n"
            "(支持批量发票，PDF 需含文本层；按 ? 查看使用说明)"
        )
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


# ================= v1.3.2 U6：快捷键面板 =================
class ShortcutsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("快捷键一览")
        self.resize(540, 460)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(8)

        rows = [
            ("粘贴截图识别", "Ctrl + V"),
            ("呼出窗口并读取剪贴板", "Ctrl + Shift + O"),
            ("撤销上次编辑", "Ctrl + Z"),
            ("重做上次撤销", "Ctrl + Y"),
            ("删除队列选中项", "Delete"),
            ("复核状态循环切换", "双击「复核状态」单元格"),
            ("批量标记复核状态", "右键 → 标记复核状态"),
            ("批量修改字段", "右键 → 批量修改选中行"),
            ("查看原图 / PDF", "双击文件名列"),
            ("仅导出当前筛选", "顶部「复核」下拉框"),
            ("使用说明", "工具栏「?」按钮"),
        ]

        table = QTableWidget(len(rows), 2)
        table.setHorizontalHeaderLabels(["操作", "快捷键 / 方式"])
        table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.verticalHeader().setVisible(False)
        table.horizontalHeader().setStretchLastSection(True)
        for i, (op, key) in enumerate(rows):
            table.setItem(i, 0, QTableWidgetItem(op))
            table.setItem(i, 1, QTableWidgetItem(key))
        table.resizeColumnsToContents()
        table.setColumnWidth(0, 240)
        layout.addWidget(table)

        btn_close = QPushButton("知道了")
        btn_close.setObjectName("PrimaryBtn")
        btn_close.clicked.connect(self.accept)
        bottom = QHBoxLayout()
        bottom.addStretch()
        bottom.addWidget(btn_close)
        layout.addLayout(bottom)


class HelpDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("水果票据 - 使用说明")
        self.resize(660, 680)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 20, 20, 20)

        text = QTextEdit()
        text.setReadOnly(True)
        text.setHtml(f"""
        <h2 style="color:#1F2937;">🍎 水果票据 v{CURRENT_VERSION} 使用说明</h2>

        <p><b>1. 快速截图与识别</b><br>
        • <code>Win + Shift + S</code> 截图 → 回本软件 <code>Ctrl + V</code> 粘贴；<br>
        • 或直接拖拽本地图片 / PDF；<br>
        • 全局快捷键 <code>Ctrl + Shift + O</code> 呼出并读取剪贴板。</p>

        <p><b>2. 新增字段（v1.3.2）</b><br>
        • 识别会输出 <b>发票类型</b>（专票/普票/全电/火车/航空/出租/机打）、<b>发票代码</b>、<b>销方名称</b>；<br>
        • 自动按明细归类 <b>费用类别</b>（差旅/交通/餐饮/办公/其他），可在主表格直接修改；<br>
        • 若金额（不含税）+ 税额 ≠ 价税合计（差 &gt; 0.02），明细列追加「金额校验不一致」提示。</p>

        <p><b>3. 主表格操作</b><br>
        • 双击「复核状态」循环切换：未复核 → 已复核 → 存疑 → 未复核；<br>
        • 多选行 + 右键可 <b>批量标记复核状态</b>、<b>批量修改任意字段</b>；<br>
        • <code>Ctrl + Z</code> / <code>Ctrl + Y</code> 撤销/重做表格编辑；<br>
        • 表格排序后切换筛选，排序方式保留。</p>

        <p><b>4. 批量识别</b><br>
        • 开始后按钮变为「取消识别」，点击立即取消（已识别的结果保留）；<br>
        • 3 张之后显示 <b>预计剩余时间</b>；<br>
        • 队列支持拖拽调整顺序（文件识别顺序与队列一致）。</p>

        <p><b>5. 历史台账备份/恢复</b><br>
        • 「历史记录」面板 → 备份/恢复，二次确认；<br>
        • 恢复保留备份中的全部记录（不触发 365 天自动清理）。</p>

        <p><b>6. 重复发票预警</b><br>
        • 黄色高亮：批次内重复；<br>
        • 浅红色高亮：与历史库重复。</p>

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
                    self, "发现新版本",
                    f"发现新版本 v{info.version}（当前 v{CURRENT_VERSION}）\n\n"
                    f"{info.release_notes or '无更新说明'}\n\n是否打开下载页面？",
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes,
                )
                if ret == QMessageBox.Yes:
                    QDesktopServices.openUrl(QUrl(info.download_url))
            else:
                QMessageBox.information(self, "检查完成", f"当前已是最新版本 v{CURRENT_VERSION}")
        finally:
            self.btn_check_update.setEnabled(True)
            self.btn_check_update.setText("立即检查更新")


class ReimbursementDialog(QDialog):
    """报销单导出弹窗（v1.3.1 功能，v1.3.2 使用动态索引读取新表头）"""

    def __init__(self, batch_results, parent=None):
        super().__init__(parent)
        self.setWindowTitle("导出报销单")
        self.resize(1100, 700)
        self.batch_results = list(batch_results)
        self.rows = []
        self._build_rows()
        self.init_ui()
        self.refresh_table()
        self._calc_summary()

    def _build_rows(self):
        idx_no = BATCH_HEADERS.index("发票号码/单号")
        idx_date = BATCH_HEADERS.index("开票日期")
        idx_amount = BATCH_HEADERS.index("金额")
        idx_tax = BATCH_HEADERS.index("税号")
        idx_detail = BATCH_HEADERS.index("明细/备注")
        idx_other = BATCH_HEADERS.index("其他字段")
        idx_category = BATCH_HEADERS.index("费用类别")

        raw = []
        for br in self.batch_results:
            data = br.data
            raw.append({
                "filename": data[0] if len(data) > 0 else "",
                "invoice_no": data[idx_no] if len(data) > idx_no else "",
                "invoice_date": data[idx_date] if len(data) > idx_date else "",
                "amount": data[idx_amount] if len(data) > idx_amount else "",
                "tax_no": data[idx_tax] if len(data) > idx_tax else "",
                "detail": data[idx_detail] if len(data) > idx_detail else "",
                "other": data[idx_other] if len(data) > idx_other else "",
                "category": data[idx_category] if len(data) > idx_category else "",
                "review_status": br.review_status,
                "is_low_conf": br.is_low_conf,
            })
        self.rows = normalize_reimbursement_rows(raw)

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        info1 = QHBoxLayout()
        info1.setSpacing(8)
        info1.addWidget(QLabel("标题："))
        self.inp_title = QLineEdit("费用报销单")
        self.inp_title.setFixedWidth(170)
        info1.addWidget(self.inp_title)
        info1.addWidget(QLabel("制单人："))
        self.inp_operator = QLineEdit("")
        self.inp_operator.setFixedWidth(110)
        info1.addWidget(self.inp_operator)
        info1.addWidget(QLabel("部门："))
        self.inp_department = QLineEdit("")
        self.inp_department.setFixedWidth(130)
        info1.addWidget(self.inp_department)
        info1.addStretch()
        info1.addWidget(QLabel("模板："))
        self.cmb_template = QComboBox()
        for code, name, _desc in TEMPLATES:
            self.cmb_template.addItem(name, code)
        self.cmb_template.setMinimumWidth(210)
        self.cmb_template.currentIndexChanged.connect(self._on_template_changed)
        info1.addWidget(self.cmb_template)
        layout.addLayout(info1)

        info2 = QHBoxLayout()
        info2.setSpacing(8)
        info2.addWidget(QLabel("事由："))
        self.inp_reason = QLineEdit("")
        self.inp_reason.setPlaceholderText("如：2026年12月差旅费报销")
        info2.addWidget(self.inp_reason, 1)
        self.lbl_template_desc = QLabel("")
        self.lbl_template_desc.setStyleSheet("color: #64748B;")
        info2.addWidget(self.lbl_template_desc)
        layout.addLayout(info2)

        summary_bar = QHBoxLayout()
        summary_bar.setSpacing(12)
        self.lbl_total = QLabel("")
        self.lbl_total.setStyleSheet("font-weight: bold; color: #2563EB; font-size: 14px;")
        self.lbl_cat = QLabel("")
        self.lbl_cat.setStyleSheet("color: #475569;")
        summary_bar.addWidget(self.lbl_total)
        summary_bar.addStretch()
        summary_bar.addWidget(self.lbl_cat)
        layout.addLayout(summary_bar)

        self.table = QTableWidget()
        self.table.setColumnCount(7)
        self.table.setHorizontalHeaderLabels([
            "发票号码/单号", "开票日期", "费用类别（可改）", "金额",
            "明细/备注", "复核状态", "备注/异常"
        ])
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.verticalHeader().setVisible(False)
        layout.addWidget(self.table, 1)

        btn_bar = QHBoxLayout()
        btn_bar.addStretch()
        btn_export = QPushButton("导出为 Excel")
        btn_export.setObjectName("ExportBtn")
        btn_export.clicked.connect(self._export)
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_bar.addWidget(btn_export)
        btn_bar.addWidget(btn_cancel)
        layout.addLayout(btn_bar)

        self._on_template_changed()

    def _on_template_changed(self):
        code = self.cmb_template.currentData()
        desc = ""
        for c, _name, d in TEMPLATES:
            if c == code:
                desc = d
                break
        self.lbl_template_desc.setText(desc)

    def refresh_table(self):
        self.table.setRowCount(len(self.rows))
        for i, r in enumerate(self.rows):
            self.table.setItem(i, 0, QTableWidgetItem(str(r["invoice_no"])))
            self.table.setItem(i, 1, QTableWidgetItem(str(r["date_text"])))

            combo = QComboBox()
            combo.addItems(CATEGORIES)
            if r["category"] in CATEGORIES:
                combo.setCurrentText(r["category"])
            combo.currentTextChanged.connect(partial(self._on_category_changed, i))
            self.table.setCellWidget(i, 2, combo)

            amt_item = QTableWidgetItem(f"{r['amount']:,.2f}")
            amt_item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            self.table.setItem(i, 3, amt_item)

            self.table.setItem(i, 4, QTableWidgetItem(str(r["detail"] or "")))

            status_item = QTableWidgetItem(str(r["review_status"]))
            if r["review_status"] == "已复核":
                status_item.setForeground(QBrush(QColor("#059669")))
                status_item.setBackground(QBrush(QColor("#E2EFDA")))
            elif r["review_status"] == "存疑":
                status_item.setForeground(QBrush(QColor("#B45309")))
                status_item.setBackground(QBrush(QColor("#FEF3C7")))
            self.table.setItem(i, 5, status_item)

            self.table.setItem(i, 6, QTableWidgetItem(str(r["notes"] or "")))

        self.table.resizeColumnsToContents()
        if self.table.columnWidth(4) > 280:
            self.table.setColumnWidth(4, 280)
        if self.table.columnWidth(0) > 200:
            self.table.setColumnWidth(0, 200)

    def _on_category_changed(self, idx, text):
        if 0 <= idx < len(self.rows):
            self.rows[idx]["category"] = text if text in CATEGORIES else "其他"
            self._calc_summary()

    def _calc_summary(self):
        total = Decimal("0.00")
        cat_summary = {c: [0, Decimal("0.00")] for c in CATEGORIES}
        for r in self.rows:
            amt = r.get("amount", Decimal("0.00"))
            if not isinstance(amt, Decimal):
                amt = Decimal(str(amt or 0))
            total += amt
            cat = r.get("category", "其他")
            if cat not in cat_summary:
                cat = "其他"
            cat_summary[cat][0] += 1
            cat_summary[cat][1] += amt

        self.lbl_total.setText(
            f"共 {len(self.rows)} 张    合计：¥{total:,.2f}    大写：{to_chinese_capital(total)}"
        )
        parts = [
            f"{c} {cat_summary[c][0]}张 ¥{cat_summary[c][1]:,.2f}"
            for c in CATEGORIES
            if cat_summary[c][0] > 0
        ]
        self.lbl_cat.setText("类别小计：" + (" ｜ ".join(parts) if parts else "无"))

    def _export(self):
        code = self.cmb_template.currentData() or "standard"
        title = self.inp_title.text().strip() or "费用报销单"
        operator = self.inp_operator.text().strip()
        department = self.inp_department.text().strip()
        reason = self.inp_reason.text().strip()

        default_name = f"报销单_{datetime.now().strftime('%Y%m%d')}.xlsx"
        file_path, _ = QFileDialog.getSaveFileName(
            self, "导出报销单", default_name, "Excel 文件 (*.xlsx)"
        )
        if not file_path:
            return

        try:
            summary = export_reimbursement(
                file_path,
                self.rows,
                title=title,
                operator=operator,
                department=department,
                reason=reason,
                template=code,
            )
            tmpl_name = {c: n for c, n, _ in TEMPLATES}.get(code, code)
            QMessageBox.information(
                self,
                "成功",
                f"已按「{tmpl_name}」导出：\n{file_path}\n\n"
                f"共 {summary['count']} 张\n"
                f"合计：¥{summary['total']:,.2f}\n"
                f"大写：{summary['capital']}",
            )
            self.accept()
        except Exception as e:
            QMessageBox.critical(self, "导出失败", str(e))


class HistoryDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("历史识别台账")
        self.resize(1220, 680)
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
        self.headers = [
            "ID", "识别时间", "发票号码", "开票日期", "金额",
            "发票类型", "费用类别", "税号", "明细/备注", "文件名", "复核状态"
        ]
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

        btn_backup = QPushButton("备份数据库")
        btn_backup.clicked.connect(self.backup_db)

        btn_restore = QPushButton("恢复数据库")
        btn_restore.clicked.connect(self.restore_db)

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
        bottom_bar.addWidget(btn_backup)
        bottom_bar.addWidget(btn_restore)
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
                rec.get("invoice_type", ""),
                rec.get("category", ""),
                rec.get("tax_no", ""),
                rec.get("details", ""),
                rec.get("filename", ""),
                rec.get("review_status", "未复核"),
            ]
            for j, val in enumerate(values):
                item = QTableWidgetItem(str(val))
                if j == 10:
                    if val == "已复核":
                        item.setForeground(QBrush(QColor("#059669")))
                    elif val == "存疑":
                        item.setBackground(QBrush(QColor("#FEF3C7")))
                self.table.setItem(i, j, item)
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
                "ID", "识别时间", "发票号码", "发票代码", "发票类型",
                "开票日期", "金额", "税号", "销方名称", "费用类别",
                "明细/备注", "文件名", "复核状态", "图片路径",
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
                    rec.get("invoice_code", ""),
                    rec.get("invoice_type", ""),
                    rec.get("invoice_date", ""),
                    rec.get("amount_str", ""),
                    rec.get("tax_no", ""),
                    rec.get("seller_name", ""),
                    rec.get("category", ""),
                    rec.get("details", ""),
                    rec.get("filename", ""),
                    rec.get("review_status", "未复核"),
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

    def backup_db(self):
        default_name = f"FruitInvoice_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
        file_path, _ = QFileDialog.getSaveFileName(
            self, "导出数据库备份", default_name, "SQLite 数据库 (*.db)"
        )
        if not file_path:
            return
        try:
            db.backup_database(file_path)
            size_kb = Path(file_path).stat().st_size / 1024
            QMessageBox.information(
                self, "备份成功",
                f"数据库已备份至：\n{file_path}\n\n大小：{size_kb:,.1f} KB"
            )
        except Exception as e:
            QMessageBox.critical(self, "备份失败", str(e))

    def restore_db(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择数据库备份文件", "", "SQLite 数据库 (*.db)"
        )
        if not file_path:
            return
        ret1 = QMessageBox.warning(
            self, "危险操作",
            f"恢复将覆盖当前所有历史记录！\n\n"
            f"备份来源：{file_path}\n\n"
            f"确定继续吗？此操作不可撤销！",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        )
        if ret1 != QMessageBox.Yes:
            return
        ret2 = QMessageBox.warning(
            self, "请再次确认",
            "当前全部历史记录将被清除并替换为备份内容。\n\n最后一次确认，继续？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        )
        if ret2 != QMessageBox.Yes:
            return
        try:
            db.restore_database(file_path)
            self.load_data()
            QMessageBox.information(
                self, "恢复成功",
                "数据库已恢复，历史记录已刷新。\n\n如打开较久前备份，数据会被完整还原。"
            )
        except Exception as e:
            QMessageBox.critical(self, "恢复失败", str(e))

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
        self.resize(1280, 820)

        self.image_queue = []
        self.batch_results = []

        # P2：并发自适应
        user_conc = settings.get("ocr_concurrency", "auto")
        if user_conc == "auto" or user_conc is None:
            self._max_workers = _calc_max_workers()
        else:
            try:
                self._max_workers = max(1, min(8, int(user_conc)))
            except Exception:
                self._max_workers = _calc_max_workers()
        print(f"[OCR] max_workers = {self._max_workers}")
        self.executor = ThreadPoolExecutor(max_workers=self._max_workers)

        self.workers = []
        self.results_dict = {}
        self.processed_invoices = set()
        self.total_tasks = 0
        self.completed_tasks = 0

        # v1.3.2 状态
        self._batch_running = False
        self._batch_cancelled = False
        self._re_recognizing = 0
        self._current_batch_id: Optional[str] = None
        self._batch_start_time = 0.0
        self._columns_sized = False
        self._existing_nos = set()  # P5 预加载

        self.db_enabled = False
        try:
            db.init_db()
            self.db_enabled = True
        except Exception as e:
            print("数据库初始化失败，已禁用历史记录功能:", e)
            self.db_enabled = False

        # U2：撤销栈
        self.undo_stack = QUndoStack(self)
        self.undo_stack.setUndoLimit(20)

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

    def init_update_ui(self):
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
        auto = settings.get("auto_check_update", True)
        if not auto:
            return
        self._update_timer = QTimer(self)
        self._update_timer.setSingleShot(True)
        self._update_timer.setInterval(2000)
        self._update_timer.timeout.connect(self.start_update_check)
        self._update_timer.start()

    def start_update_check(self):
        self.update_thread = UpdateCheckThread(CURRENT_VERSION, self)
        self.update_thread.update_available.connect(self.on_update_check_result)
        self.update_thread.finished.connect(self.update_thread.deleteLater)
        self.update_thread.start()

    def on_update_check_result(self, version, download_url, release_notes):
        self._latest_update_url = download_url or (GITCODE_REPO_URL + "/releases")
        self.update_label.setText(f"✨ 发现新版本 v{version}（当前 v{CURRENT_VERSION}）")
        self.update_label.setToolTip(
            f"点击前往下载\n{release_notes}" if release_notes else "点击前往下载"
        )
        self.update_label.setVisible(True)
        try:
            self.tray_icon.showMessage(
                "✨ 发现新版本",
                f"水果票据 v{version} 已发布（当前 v{CURRENT_VERSION}）",
                QSystemTrayIcon.Information, 6000,
            )
        except Exception:
            pass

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
        self.btn_ocr.setEnabled(False)

        self.btn_history = QPushButton("历史记录")
        self.btn_history.clicked.connect(self.open_history)

        self.btn_shortcuts = QPushButton("⌨")
        self.btn_shortcuts.setObjectName("HelpBtn")
        self.btn_shortcuts.setToolTip("快捷键一览")
        self.btn_shortcuts.clicked.connect(self.open_shortcuts)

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
        bar.addWidget(self.btn_shortcuts)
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
        left_layout.addWidget(QLabel("待识别队列（可拖拽排序）："))
        left_layout.addWidget(self.list_queue, 2)

        # U5：队列拖拽排序
        self.list_queue.setDefaultDropAction(Qt.MoveAction)
        self.list_queue.setDragEnabled(True)
        self.list_queue.setAcceptDrops(True)
        self.list_queue.setDragDropMode(QAbstractItemView.InternalMove)
        self.list_queue.setDropIndicatorShown(True)
        try:
            self.list_queue.model().rowsMoved.connect(self._on_queue_reordered)
        except Exception:
            pass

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
        self.fmt.setMinimumWidth(150)
        self.fmt.currentIndexChanged.connect(self.refresh_preview)

        self.lbl_filter = QLabel("复核：")
        self.review_filter = QComboBox()
        self.review_filter.addItems(["全部", "未复核", "已复核", "存疑"])
        self.review_filter.setMinimumWidth(90)
        self.review_filter.currentIndexChanged.connect(self.refresh_preview)

        self.btn_reimburse = QPushButton("导出报销单")
        self.btn_reimburse.setObjectName("ExportBtn")
        self.btn_reimburse.clicked.connect(self.open_reimbursement_dialog)
        self.btn_reimburse.setEnabled(False)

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
        out_bar.addSpacing(8)
        out_bar.addWidget(self.lbl_filter)
        out_bar.addWidget(self.review_filter)
        out_bar.addStretch()
        out_bar.addWidget(self.btn_reimburse)
        out_bar.addWidget(self.btn_export)
        out_bar.addWidget(self.btn_copy)
        right_layout.addLayout(out_bar)

        self.table = QTableWidget()
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked
            | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.SelectedClicked
        )
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.table.horizontalHeader().setSectionsClickable(True)
        self.table.itemDoubleClicked.connect(self.on_table_double_click)
        self.table.itemChanged.connect(self.on_item_changed)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_table_context_menu)
        right_layout.addWidget(self.table, 1)

        # U2：撤销/重做
        undo_act = QAction("撤销", self)
        undo_act.setShortcut(QKeySequence.Undo)
        undo_act.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        undo_act.triggered.connect(self.undo_stack.undo)
        self.table.addAction(undo_act)

        redo_act = QAction("重做", self)
        redo_act.setShortcut(QKeySequence.Redo)
        redo_act.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        redo_act.triggered.connect(self.undo_stack.redo)
        self.table.addAction(redo_act)

        self.text_preview = QTextEdit()
        self.text_preview.setReadOnly(True)
        self.text_preview.setVisible(False)
        right_layout.addWidget(self.text_preview, 1)

        splitter.addWidget(right_widget)
        splitter.setSizes([310, 970])
        root.addWidget(splitter, 1)

        paste_act = QAction(self)
        paste_act.setShortcut(QKeySequence.Paste)
        paste_act.triggered.connect(self.paste_from_clipboard)
        self.addAction(paste_act)

        # 连接开始按钮 & 显示空状态
        self._connect_start_btn()
        self._show_empty_state()

    def _connect_start_btn(self):
        try:
            self.btn_ocr.clicked.disconnect()
        except Exception:
            pass
        self.btn_ocr.clicked.connect(self.start_batch_ocr)
        self.btn_ocr.setText("开始批量识别")
        self.btn_ocr.setEnabled(len(self.image_queue) > 0)

    def _connect_cancel_btn(self):
        try:
            self.btn_ocr.clicked.disconnect()
        except Exception:
            pass
        self.btn_ocr.clicked.connect(self.cancel_batch_ocr)
        self.btn_ocr.setText("取消识别")
        self.btn_ocr.setEnabled(True)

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
        # U9：保存列宽
        self._save_column_widths()
        t = getattr(self, "update_thread", None)
        if t is not None and t.isRunning():
            t.wait(3000)
        if self.tray_icon.isVisible():
            self.hide()
            self.tray_icon.showMessage(
                "水果票据",
                "已最小化到托盘，按 Ctrl+Shift+O 可快速呼出截图识别。",
                QSystemTrayIcon.Information, 3000
            )
            event.ignore()
        else:
            event.accept()

    def cleanup(self):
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
        HelpDialog(self).exec()

    def open_shortcuts(self):
        ShortcutsDialog(self).exec()

    def open_history(self):
        if not self.db_enabled:
            QMessageBox.warning(
                self, "历史记录不可用",
                "本地数据库初始化失败，历史记录功能已禁用。\n识别、复制与导出 Excel 不受影响。"
            )
            return
        try:
            HistoryDialog(self).exec()
        except Exception as e:
            self.db_enabled = False
            QMessageBox.warning(
                self, "历史记录不可用",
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

        if not self._batch_running:
            self.btn_ocr.setEnabled(len(self.image_queue) > 0)
        if self.completed_tasks == 0 or self.completed_tasks == self.total_tasks:
            self.table.setRowCount(0)
            self.table.setColumnCount(0)
            self.btn_copy.setEnabled(False)
            self.btn_export.setEnabled(False)
            self.btn_reimburse.setEnabled(False)

    def _on_queue_reordered(self, *args):
        """U5：拖拽后同步 image_queue"""
        new_order = []
        for i in range(self.list_queue.count()):
            it = self.list_queue.item(i)
            path = it.data(Qt.UserRole)
            if path:
                new_order.append(path)
        self.image_queue = new_order

    def remove_selected_from_queue(self):
        if self._batch_running:
            return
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
        self.results_dict.clear()
        self.table.setRowCount(0)
        self.table.setColumnCount(0)
        self.text_preview.clear()
        self.btn_ocr.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.btn_export.setEnabled(False)
        self.btn_reimburse.setEnabled(False)
        self.progress_bar.setVisible(False)
        self.lbl_status.setVisible(False)
        self.undo_stack.clear()
        self._show_empty_state()

    def paste_from_clipboard(self):
        self.add_images_to_queue(["clipboard"])

    def load_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择文件(可多选)", "", FILE_DIALOG_FILTER
        )
        if paths:
            self.add_images_to_queue(paths)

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
        if not self.image_queue or self._batch_running:
            return

        # v1.3.2 U1：用 batch_id 隔离批次
        self._current_batch_id = uuid.uuid4().hex
        batch_id = self._current_batch_id
        self._batch_cancelled = False
        self._batch_start_time = time.time()

        self._batch_running = True
        self.btn_clear.setEnabled(False)
        self.btn_load.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.btn_export.setEnabled(False)
        self.btn_reimburse.setEnabled(False)
        self.table.setContextMenuPolicy(Qt.NoContextMenu)
        self._connect_cancel_btn()

        # P5：预加载已有发票号
        if self.db_enabled:
            try:
                self._existing_nos = db.load_existing_invoice_nos()
            except Exception as e:
                print(f"预加载历史发票号失败: {e}")
                self._existing_nos = set()
        else:
            self._existing_nos = set()

        self.batch_results.clear()
        self.results_dict.clear()
        self.processed_invoices.clear()
        self.list_queue.clearSelection()
        self.undo_stack.clear()

        self.table.blockSignals(True)
        self.table.setSortingEnabled(False)
        self.table.setColumnCount(len(BATCH_HEADERS))
        self.table.setHorizontalHeaderLabels(BATCH_HEADERS)
        self.table.setRowCount(0)
        self.table.setSortingEnabled(True)
        self.table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.table.horizontalHeader().setVisible(True)
        self.table.blockSignals(False)

        self.total_tasks = len(self.image_queue)
        self.completed_tasks = 0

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
            worker.finished.connect(partial(self.on_single_ocr_done, batch_id))
            worker.error.connect(partial(self.on_single_ocr_error, batch_id))
            self.workers.append(worker)
            self.executor.submit(worker.run)

    def cancel_batch_ocr(self):
        """U1：取消批量识别（已完成的保留，未开始的跳过）"""
        if not self._batch_running:
            return
        self._batch_cancelled = True
        # 立即让旧信号失效
        self._current_batch_id = None
        self.statusBar().showMessage("已取消批量识别", 4000)
        self.on_batch_finished()

    def _build_row_data(self, img_path, pairs, is_low_conf, review_status="未复核", category=None):
        row_data = [self._display_filename(img_path, is_low_conf=is_low_conf)]
        pair_dict = dict(pairs)
        for header in BATCH_PAIR_HEADERS:
            row_data.append(pair_dict.get(header, ""))

        if category is None:
            detail = pair_dict.get("明细/备注", "")
            other = "; ".join(f"{k}:{v}" for k, v in pairs if k not in BATCH_PAIR_HEADERS)
            category = classify_expense(detail, other)

        row_data.append(category)
        row_data.append("; ".join(f"{k}:{v}" for k, v in pairs if k not in BATCH_PAIR_HEADERS))
        row_data.append(review_status)
        return row_data

    def _update_progress_status(self):
        if self.progress_bar.maximum() == 0:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setStyleSheet("color: #2563EB; font-weight: bold; font-size: 13px;")
            self.statusBar().showMessage("AI 引擎加载完毕，正在高速识别...")

        extra = ""
        if self.completed_tasks >= 3 and self._batch_start_time:
            elapsed = time.time() - self._batch_start_time
            avg = elapsed / self.completed_tasks
            remaining = (self.total_tasks - self.completed_tasks) * avg
            minutes = int(remaining // 60)
            seconds = int(remaining % 60)
            extra = f"  预计剩余 {minutes}分{seconds:02d}秒"

        self.lbl_status.setText(
            f"正在识别 {self.completed_tasks} / {self.total_tasks} ...{extra}"
        )
        self.progress_bar.setValue(self.completed_tasks)

    def on_single_ocr_done(self, batch_id, raw_result):
        if batch_id != self._current_batch_id:
            return  # 旧批次，忽略
        if self._batch_cancelled:
            return

        index = raw_result.get("index", 0)
        if index < 0 or index >= len(self.image_queue):
            return

        img_path = self.image_queue[index]
        filename = os.path.basename(img_path)
        source = raw_result.get("source", "ocr")

        pairs, field_scores, flags = structure_text_detailed(raw_result["data"])

        if source == "pdf_text":
            is_low_conf = False
        else:
            is_low_conf = raw_result.get("avg_score", 1.0) < 0.85

        pair_dict = dict(pairs)
        detail = pair_dict.get("明细/备注", "")
        other = "; ".join(f"{k}:{v}" for k, v in pairs if k not in BATCH_PAIR_HEADERS)
        category = classify_expense(detail, other)

        row_data = self._build_row_data(
            img_path, pairs, is_low_conf,
            review_status="未复核",
            category=category,
        )

        invoice_no_raw = pair_dict.get("发票号码/单号", "")
        clean_no = invoice_no_raw.replace(" [⚠️长度异常]", "").strip()

        is_batch_dup = False
        is_hist_dup = False
        if clean_no and clean_no != "识别失败":
            if clean_no in self.processed_invoices:
                is_batch_dup = True
            else:
                self.processed_invoices.add(clean_no)
                # 优先用预加载集合（P5）
                if clean_no in self._existing_nos:
                    is_hist_dup = True
                    self.statusBar().showMessage(f"⚠️ 发现历史重复报销发票：{clean_no}", 5000)
                elif self.db_enabled:
                    try:
                        is_hist_dup = db.exists_invoice(clean_no)
                        if is_hist_dup:
                            self._existing_nos.add(clean_no)
                            self.statusBar().showMessage(f"⚠️ 发现历史重复报销发票：{clean_no}", 5000)
                    except Exception as e:
                        print("历史查重失败，已禁用历史功能:", e)
                        self.db_enabled = False

        db_id = None
        if self.db_enabled:
            try:
                db_id = db.insert_invoice(
                    invoice_no=clean_no,
                    invoice_date=pair_dict.get("开票日期", ""),
                    amount_str=pair_dict.get("金额", ""),
                    tax_no=pair_dict.get("税号", ""),
                    details=detail,
                    filename=filename,
                    image_path=img_path,
                    is_low_conf=is_low_conf,
                    review_status="未复核",
                    invoice_type=pair_dict.get("发票类型", ""),
                    invoice_code=pair_dict.get("发票代码", ""),
                    seller_name=pair_dict.get("销方名称", ""),
                    category=category,
                    field_scores_json=json.dumps(field_scores, ensure_ascii=False) if field_scores else "",
                    amount_suspicious=1 if flags.get("amount_suspicious") else 0,
                )
                if clean_no:
                    self._existing_nos.add(clean_no)
            except Exception as e:
                print("写入历史数据库失败，已禁用历史功能:", e)
                self.db_enabled = False

        is_duplicate = is_batch_dup or is_hist_dup
        self.results_dict[index] = BatchRow(
            data=row_data,
            is_low_conf=is_low_conf,
            is_duplicate=is_duplicate,
            is_hist_dup=is_hist_dup,
            img_path=img_path,
            review_status="未复核",
            db_id=db_id,
        )

        self.completed_tasks += 1
        self._update_progress_status()

        if self.completed_tasks >= self.total_tasks:
            self.on_batch_finished()

    def on_single_ocr_error(self, batch_id, msg, index):
        if batch_id != self._current_batch_id:
            return
        if self._batch_cancelled:
            return
        if index < 0 or index >= len(self.image_queue):
            return

        img_path = self.image_queue[index]
        display_name = self._display_filename(img_path, is_failed=True)
        row_data = [
            display_name,   # 文件名
            "识别失败",     # 发票号码
            "",             # 发票代码
            "",             # 发票类型
            "",             # 开票日期
            "",             # 金额
            "",             # 税号
            "",             # 销方名称
            "",             # 明细/备注
            "",             # 费用类别
            msg,            # 其他字段（错误信息）
            "未复核",       # 复核状态
        ]
        self.results_dict[index] = BatchRow(
            data=row_data,
            is_low_conf=True,
            is_duplicate=False,
            is_hist_dup=False,
            img_path=img_path,
            review_status="未复核",
            db_id=None,
        )
        self.completed_tasks += 1
        self._update_progress_status()

        if self.completed_tasks >= self.total_tasks:
            self.on_batch_finished()

    def on_batch_finished(self):
        was_cancelled = self._batch_cancelled
        self._batch_running = False
        self._batch_cancelled = False

        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.btn_clear.setEnabled(True)
        self.btn_load.setEnabled(True)
        self._connect_start_btn()
        self.btn_copy.setEnabled(True)
        self.btn_export.setEnabled(True)
        self.btn_reimburse.setEnabled(True)
        self.progress_bar.setVisible(False)
        self.lbl_status.setVisible(False)

        for i in range(self.total_tasks):
            if i in self.results_dict:
                self.batch_results.append(self.results_dict[i])

        self.refresh_preview()

        if was_cancelled:
            self.statusBar().showMessage(
                f"已取消，保留 {len(self.batch_results)} 张已识别结果", 5000
            )
        else:
            self.statusBar().showMessage("批量识别完成！", 5000)
            hist_dups = sum(1 for r in self.batch_results if r.is_hist_dup)
            batch_dups = sum(1 for r in self.batch_results if r.is_duplicate and not r.is_hist_dup)
            if hist_dups > 0 or batch_dups > 0:
                parts = []
                if hist_dups > 0:
                    parts.append(f"{hist_dups} 张历史重复报销发票（浅红色高亮）")
                if batch_dups > 0:
                    parts.append(f"{batch_dups} 张本次批次内重复发票（浅黄色高亮）")
                QMessageBox.warning(
                    self, "重复发票警告",
                    "发现 " + "，".join(parts) + "！\n请在表格中核对高亮行。",
                )

    # ================= 表格渲染 =================
    def _apply_review_cell_style(self, item, status):
        if status == "已复核":
            item.setForeground(QBrush(QColor("#059669")))
            item.setBackground(QBrush(QColor("#E2EFDA")))
        elif status == "存疑":
            item.setForeground(QBrush(QColor("#B45309")))
            item.setBackground(QBrush(QColor("#FEF3C7")))
        else:
            item.setForeground(QBrush(QColor("#1F2937")))
            item.setBackground(QBrush())
        item.setToolTip("双击切换：未复核 → 已复核 → 存疑")

    def _show_empty_state(self):
        """U8：无结果时的引导"""
        if self.table.rowCount() == 1 and self.table.columnCount() == 1:
            return  # 已经是空状态
        self.table.blockSignals(True)
        try:
            self.table.clearContents()
            self.table.setColumnCount(1)
            self.table.setHorizontalHeaderLabels([""])
            self.table.setRowCount(1)
            item = QTableWidgetItem(
                "暂无识别结果。拖入图片/PDF 或点「粘贴截图」开始。\n按 ? 查看使用说明"
            )
            item.setTextAlignment(Qt.AlignCenter)
            item.setFlags(Qt.ItemIsEnabled)
            item.setForeground(QBrush(QColor("#9CA3AF")))
            self.table.setItem(0, 0, item)
            self.table.horizontalHeader().setVisible(False)
        finally:
            self.table.blockSignals(False)

    def refresh_preview(self):
        if not self.batch_results:
            self._show_empty_state()
            return

        self.table.setVisible(True)
        self.table.horizontalHeader().setVisible(True)
        self.text_preview.setVisible(False)

        # P1：保留用户排序
        sort_col = self.table.horizontalHeader().sortIndicatorSection()
        sort_order = self.table.horizontalHeader().sortIndicatorOrder()

        filter_status = (
            self.review_filter.currentText() if hasattr(self, "review_filter") else "全部"
        )
        visible_indices = []
        for idx, br in enumerate(self.batch_results):
            if filter_status == "全部" or br.review_status == filter_status:
                visible_indices.append(idx)

        self.table.blockSignals(True)
        self.table.setSortingEnabled(False)
        self.table.clearContents()
        self.table.setColumnCount(len(BATCH_HEADERS))
        self.table.setHorizontalHeaderLabels(BATCH_HEADERS)
        self.table.setRowCount(len(visible_indices))

        for row_idx, source_idx in enumerate(visible_indices):
            self._render_row(row_idx, source_idx)

        # P1：只在首次 resize，之后保留用户列宽
        if not self._columns_sized:
            self.table.resizeColumnsToContents()
            detail_col_idx = BATCH_HEADERS.index("明细/备注")
            if self.table.columnWidth(detail_col_idx) > 250:
                self.table.setColumnWidth(detail_col_idx, 250)
            self._columns_sized = True
            self._restore_column_widths()

        self.table.setSortingEnabled(True)
        if sort_col >= 0:
            self.table.horizontalHeader().setSortIndicator(sort_col, sort_order)
            self.table.sortItems(sort_col, sort_order)
        else:
            self.table.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
        self.table.blockSignals(False)

        self.btn_copy.setEnabled(True)
        self.btn_export.setEnabled(True)
        self.btn_reimburse.setEnabled(True)

    def _render_row(self, row_idx, source_idx):
        """把 batch_results[source_idx] 渲染到 table 的 row_idx 行"""
        br = self.batch_results[source_idx]
        row = br.data
        for j, cell in enumerate(row):
            header = BATCH_HEADERS[j] if j < len(BATCH_HEADERS) else ""
            if header == "金额":
                item = SortableTableWidgetItem(str(cell), parse_amount_sort_key(cell))
            elif header == "开票日期":
                item = SortableTableWidgetItem(str(cell), parse_date_sort_key(cell))
            else:
                item = SortableTableWidgetItem(str(cell), str(cell))

            if br.is_hist_dup:
                item.setBackground(QBrush(QColor("#FFCCCC")))
                f = item.font()
                f.setBold(True)
                item.setFont(f)
            elif br.is_duplicate:
                item.setBackground(QBrush(QColor("#FFF2CC")))
                f = item.font()
                f.setBold(True)
                item.setFont(f)

            if br.is_low_conf:
                item.setForeground(Qt.red)

            if header == "复核状态":
                self._apply_review_cell_style(item, br.review_status)

            if j == 0:
                item.setData(Qt.UserRole, br.img_path)
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
            if header == "复核状态":
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)

            item.setData(Qt.UserRole + 1, source_idx)
            item.setData(Qt.UserRole + 2, j)
            self.table.setItem(row_idx, j, item)

    def _restore_column_widths(self):
        """U9：恢复上次的列宽"""
        try:
            json_str = settings.get(COLUMN_WIDTHS_KEY, "")
            if not json_str:
                return
            widths = json.loads(json_str)
            if not isinstance(widths, list) or len(widths) != self.table.columnCount():
                return
            for i, w in enumerate(widths):
                if w and w > 0:
                    self.table.setColumnWidth(i, int(w))
        except Exception:
            pass

    def _save_column_widths(self):
        """U9：保存当前列宽"""
        try:
            if self.table.columnCount() <= 1:
                return
            widths = [self.table.columnWidth(i) for i in range(self.table.columnCount())]
            settings.set_value(COLUMN_WIDTHS_KEY, json.dumps(widths))
        except Exception:
            pass

    # ================= 单元格编辑 + Undo =================
    def on_item_changed(self, item):
        col = item.column()
        if col == REVIEW_COL:
            return
        idx = item.data(Qt.UserRole + 1)
        if idx is None or not (0 <= idx < len(self.batch_results)):
            return
        br = self.batch_results[idx]
        row_data = list(br.data)
        new_value = item.text().strip()
        old_value = row_data[col] if col < len(row_data) else ""
        if new_value == old_value:
            return
        cmd = CellEditCommand(self, idx, col, old_value, new_value)
        self.undo_stack.push(cmd)

    def _apply_cell_value(self, idx, col, value):
        if not (0 <= idx < len(self.batch_results)):
            return
        br = self.batch_results[idx]
        row_data = list(br.data)
        if col >= len(row_data):
            return
        if row_data[col] == value:
            return

        row_data[col] = value
        self.batch_results[idx] = br._replace(data=row_data)

        # 更新单元格显示（阻止信号避免递归）
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it and it.data(Qt.UserRole + 1) == idx:
                self.table.blockSignals(True)
                cell = self.table.item(r, col)
                if cell:
                    cell.setText(value)
                self.table.blockSignals(False)
                break

        # 数据库持久化
        header = BATCH_HEADERS[col] if col < len(BATCH_HEADERS) else ""
        db_field = HEADER_TO_DB_FIELD.get(header)
        if db_field and br.db_id is not None and self.db_enabled:
            try:
                db.update_invoice_field(br.db_id, db_field, value)
            except Exception as e:
                print(f"更新数据库 {db_field} 失败: {e}")

        self.statusBar().showMessage(
            f"已修改「{header}」，Ctrl+Z 可撤销", 3000
        )

    def on_table_double_click(self, item):
        col = item.column()
        if col == REVIEW_COL:
            idx = item.data(Qt.UserRole + 1)
            if idx is not None and 0 <= idx < len(self.batch_results):
                current = self.batch_results[idx].review_status
                next_status = REVIEW_CYCLE.get(current, "未复核")
                cmd = ReviewStatusCommand(self, idx, current, next_status)
                self.undo_stack.push(cmd)
            return
        self.show_original_image(item)

    def _set_review_status_by_idx(self, idx, status):
        """不通过 undo 直接设置（重识别等场景用）"""
        if status not in REVIEW_STATUSES:
            return
        self._apply_review_status(idx, status)

    def _apply_review_status(self, idx, status):
        if status not in REVIEW_STATUSES:
            return
        if not (0 <= idx < len(self.batch_results)):
            return
        br = self.batch_results[idx]
        if br.review_status == status:
            return

        row_data = list(br.data)
        row_data[REVIEW_COL] = status
        self.batch_results[idx] = br._replace(data=row_data, review_status=status)

        if br.db_id is not None and self.db_enabled:
            try:
                db.update_review_status(br.db_id, status)
            except Exception as e:
                print(f"更新复核状态失败: {e}")

        self._update_single_row(idx)

    def _batch_set_review_status(self, status):
        selected_rows = sorted({item.row() for item in self.table.selectedItems()})
        if not selected_rows:
            return
        changed = 0
        for r in selected_rows:
            item0 = self.table.item(r, 0)
            if item0 is None:
                continue
            idx = item0.data(Qt.UserRole + 1)
            if idx is None or not (0 <= idx < len(self.batch_results)):
                continue
            br = self.batch_results[idx]
            if br.review_status == status:
                continue
            row_data = list(br.data)
            row_data[REVIEW_COL] = status
            self.batch_results[idx] = br._replace(data=row_data, review_status=status)
            if br.db_id is not None and self.db_enabled:
                try:
                    db.update_review_status(br.db_id, status)
                except Exception as e:
                    print(f"更新复核状态失败: {e}")
            changed += 1
        if changed > 0:
            self.refresh_preview()
            self.statusBar().showMessage(f"已将 {changed} 行标记为「{status}」", 3000)

    # ================= U4：批量编辑任意字段 =================
    def _batch_edit_field(self, header):
        selected_rows = sorted({item.row() for item in self.table.selectedItems()})
        if not selected_rows:
            QMessageBox.information(self, "提示", "请先选中要修改的行")
            return

        if header == "费用类别":
            value, ok = QInputDialog.getItem(
                self, f"批量设置「{header}」", "选择值：", CATEGORIES, 0, False
            )
        elif header == "复核状态":
            value, ok = QInputDialog.getItem(
                self, f"批量设置「{header}」", "选择值：", list(REVIEW_STATUSES), 0, False
            )
        elif header == "发票类型":
            value, ok = QInputDialog.getText(
                self, f"批量设置「{header}」", "输入发票类型（如 增值税专用发票）："
            )
        else:
            value, ok = QInputDialog.getText(
                self, f"批量设置「{header}」", "请输入新值（留空表示清除）："
            )
        if not ok:
            return

        col = BATCH_HEADERS.index(header)
        changed = 0
        for r in selected_rows:
            item0 = self.table.item(r, 0)
            if item0 is None:
                continue
            idx = item0.data(Qt.UserRole + 1)
            if idx is None or not (0 <= idx < len(self.batch_results)):
                continue
            br = self.batch_results[idx]
            if col < len(br.data) and br.data[col] == value:
                continue
            self._apply_cell_value(idx, col, value)
            changed += 1

        if changed > 0:
            self.statusBar().showMessage(
                f"已将 {changed} 行「{header}」设置为 {value or '（清空）'}", 3000
            )

    def _update_single_row(self, idx):
        """只刷新一行（保持排序位置不变）"""
        if not (0 <= idx < len(self.batch_results)):
            return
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
        self._render_row(target_row, idx)
        self.table.blockSignals(False)

    # ================= 复制与导出 =================
    def copy_result(self):
        import pyperclip
        mode = self.fmt.currentText()
        data_only = [br.data for br in self.batch_results]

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

            for br in self.batch_results:
                ws.append(br.data)
                row_idx = ws.max_row
                for cell in ws[row_idx]:
                    cell.border = border
                    if br.is_hist_dup:
                        cell.fill = hist_fill
                    elif br.is_duplicate:
                        cell.fill = batch_fill
                    if br.is_low_conf:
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

    def open_reimbursement_dialog(self):
        if not self.batch_results:
            QMessageBox.information(self, "提示", "还没有识别结果")
            return
        dlg = ReimbursementDialog(self.batch_results, self)
        dlg.exec()

    # ================= 原图/PDF 预览（P6 缓存） =================
    def show_original_image(self, item):
        if item.column() != 0:
            return
        img_path = item.data(Qt.UserRole)
        if not img_path or not os.path.exists(img_path):
            QMessageBox.warning(self, "错误", "未找到原始文件，可能已被移动或删除。")
            return

        if img_path.lower().endswith(".pdf"):
            self._show_pdf_preview(img_path)
            return

        # P6：QPixmapCache
        try:
            st = os.stat(img_path)
            key = f"{img_path}:{st.st_mtime_ns}:{st.st_size}"
        except Exception:
            key = img_path

        pixmap = QPixmapCache.find(key)
        if pixmap is None or pixmap.isNull():
            pixmap = QPixmap(img_path)
            if not pixmap.isNull():
                QPixmapCache.insert(key, pixmap)

        dialog = QDialog(self)
        dialog.setWindowTitle(f"查看原图 - {os.path.basename(img_path)}")
        dialog.resize(800, 600)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(12, 12, 12, 12)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        label = QLabel()
        display_pixmap = pixmap
        if display_pixmap and not display_pixmap.isNull():
            if display_pixmap.width() > 760 or display_pixmap.height() > 560:
                display_pixmap = display_pixmap.scaled(
                    760, 560, Qt.KeepAspectRatio, Qt.SmoothTransformation
                )
            label.setPixmap(display_pixmap)
        else:
            label.setText("无法加载图片")
        label.setAlignment(Qt.AlignCenter)
        scroll.setWidget(label)
        layout.addWidget(scroll)
        dialog.exec()

    def _show_pdf_preview(self, pdf_path):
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
                "如文件被单位文档加密系统透明加密，请先用白名单程序打开或让 IT 将 FruitInvoice.exe 加入受信任进程。"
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
        dialog.setWindowTitle(f"查看 PDF - {os.path.basename(pdf_path)}（共 {num_pages} 页）")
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
                    raw, pil_image.width, pil_image.height,
                    pil_image.width * 3, QImage.Format_RGB888,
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

        btn_prev.clicked.connect(lambda: render_page(max(0, state["page"] - 1)))
        btn_next.clicked.connect(lambda: render_page(min(num_pages - 1, state["page"] + 1)))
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

    # ================= 右键菜单 =================
    def _show_selected_original(self):
        items = self.table.selectedItems()
        if not items:
            return
        row = items[0].row()
        item0 = self.table.item(row, 0)
        if item0:
            self.show_original_image(item0)

    def _show_table_context_menu(self, pos):
        if self.table.rowCount() == 0:
            return
        if self._batch_running or self._re_recognizing > 0:
            return

        item = self.table.itemAt(pos)
        if item is None:
            return

        current_row = item.row()
        current_selected_rows = {it.row() for it in self.table.selectedItems()}
        if current_row not in current_selected_rows:
            self.table.selectRow(current_row)

        menu = QMenu(self)

        act_re = QAction("🔄 重新识别此行", self)
        act_re.triggered.connect(self.re_recognize_selected)
        menu.addAction(act_re)

        act_re_all = QAction("🔄 批量重试所有失败/低置信度行", self)
        act_re_all.triggered.connect(self.re_recognize_all_failed)
        menu.addAction(act_re_all)

        menu.addSeparator()

        sub_review = menu.addMenu("☑ 标记复核状态")
        for st in REVIEW_STATUSES:
            act = QAction(st, self)
            act.triggered.connect(partial(self._batch_set_review_status, st))
            sub_review.addAction(act)

        # U4：批量修改任意字段
        sub_edit = menu.addMenu("✏ 批量修改选中行")
        for header in ("费用类别", "开票日期", "金额", "税号", "销方名称", "发票类型", "明细/备注"):
            act = QAction(header, self)
            act.triggered.connect(partial(self._batch_edit_field, header))
            sub_edit.addAction(act)

        menu.addSeparator()

        act_view = QAction("🖼 查看原图 / 打开文件", self)
        act_view.triggered.connect(self._show_selected_original)
        menu.addAction(act_view)

        menu.exec(self.table.viewport().mapToGlobal(pos))

    # ================= 重识别 =================
    def _get_selected_row_info(self):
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
        row_data = self.batch_results[idx].data
        # 发票号码在索引 1
        is_failed = "识别失败" in str(row_data[1]) if len(row_data) > 1 else False
        if is_failed:
            return True
        result = QMessageBox.question(
            self, "确认重识别",
            "重新识别将覆盖当前行所有内容（包括您的手动修改），是否继续？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes,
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
            if r.is_low_conf or (len(r.data) > 1 and "识别失败" in str(r.data[1]))
        ]
        if not failed_indices:
            QMessageBox.information(self, "提示", "没有识别失败或低置信度的行")
            return
        result = QMessageBox.question(
            self, "批量重试",
            f"将对 {len(failed_indices)} 行重新识别，是否继续？\n\n"
            f"注意：重识别仅更新当前表格，不修改历史台账。",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes,
        )
        if result != QMessageBox.Yes:
            return
        for idx in failed_indices:
            img_path = self.batch_results[idx].img_path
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
            br = self.batch_results[idx]
            img_path = br.img_path
            display_name = self._display_filename(img_path, is_failed=True)
            row_data = [
                display_name, "识别失败", "", "", "", "", "", "", "", "", msg, br.review_status,
            ]
            self.batch_results[idx] = BatchRow(
                data=row_data,
                is_low_conf=True,
                is_duplicate=False,
                is_hist_dup=False,
                img_path=img_path,
                review_status=br.review_status,
                db_id=br.db_id,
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
        br = self.batch_results[idx]
        img_path = br.img_path
        source = raw_result.get("source", "ocr")

        pairs, _scores, _flags = structure_text_detailed(raw_result["data"])

        if source == "pdf_text":
            is_low_conf = False
        else:
            is_low_conf = raw_result.get("avg_score", 1.0) < 0.85

        pair_dict = dict(pairs)
        detail = pair_dict.get("明细/备注", "")
        other = "; ".join(f"{k}:{v}" for k, v in pairs if k not in BATCH_PAIR_HEADERS)
        category = classify_expense(detail, other)

        row_data = self._build_row_data(
            img_path, pairs, is_low_conf,
            review_status=br.review_status,
            category=category,
        )

        clean_no = pair_dict.get("发票号码/单号", "").replace(" [⚠️长度异常]", "").strip()
        is_hist_dup = br.is_hist_dup  # 保留首次状态

        is_batch_dup = False
        if clean_no and clean_no != "识别失败":
            for i, r in enumerate(self.batch_results):
                if i == idx:
                    continue
                other_no = str(r.data[1]).replace(" [⚠️长度异常]", "").strip()
                if other_no == clean_no:
                    is_batch_dup = True
                    break

        is_duplicate = is_batch_dup or is_hist_dup
        self.batch_results[idx] = BatchRow(
            data=row_data,
            is_low_conf=is_low_conf,
            is_duplicate=is_duplicate,
            is_hist_dup=is_hist_dup,
            img_path=img_path,
            review_status=br.review_status,
            db_id=br.db_id,
        )

    def _restore_buttons_after_re_recognize(self):
        self.btn_ocr.setEnabled(len(self.image_queue) > 0)
        self.btn_clear.setEnabled(True)
        self.btn_load.setEnabled(True)


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")

    # P6：全局图片缓存
    QPixmapCache.setCacheLimit(64 * 1024)  # 64 MB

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