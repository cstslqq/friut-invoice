import sys
import os
import ctypes
import uuid
from ctypes import wintypes
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor

from PySide6.QtCore import Qt, QAbstractNativeEventFilter, QThread, QObject, Signal
from PySide6.QtGui import QPixmap, QAction, QKeySequence, QGuiApplication, QIcon, QColor, QBrush
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem,
    QComboBox, QTextEdit, QFileDialog, QMessageBox, QAbstractItemView,
    QListWidget, QListWidgetItem, QSplitter, QSystemTrayIcon, QMenu,
    QProgressBar, QStyle, QDialog, QScrollArea
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from ocr_worker import OCRWorker
from structurer import structure_text
from formats import to_markdown, to_csv

# 【修改点】更新表头以兼容新的明细列
BATCH_HEADERS = ["文件名", "发票号码/单号", "开票日期", "金额", "税号", "明细/备注", "其他字段"]

WM_HOTKEY = 0x0312
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
VK_O = 0x4F

def get_resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class HotkeyFilter(QAbstractNativeEventFilter):
    def __init__(self, callback):
        super().__init__()
        self.callback = callback

    def nativeEventFilter(self, eventType, message):
        if sys.platform == 'win32' and (eventType == b"windows_generic_MSG" or eventType == b"windows_dispatcher_MSG"):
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


class DropArea(QLabel):
    def __init__(self, on_images):
        super().__init__("拖入一张或多张图片，或点击此处选择文件\n(支持批量发票)")
        self.setAlignment(Qt.AlignCenter)
        self.setAcceptDrops(True)
        self.on_images = on_images
        self.setStyleSheet("border: 2px dashed #aaa; padding: 20px; color: #666; font-size: 14px;")

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls() or e.mimeData().hasImage():
            e.acceptProposedAction()

    def dropEvent(self, e):
        paths = []
        if e.mimeData().hasImage():
            self.on_images(["clipboard"])
        elif e.mimeData().hasUrls():
            for url in e.mimeData().urls():
                if url.isLocalFile():
                    ext = os.path.splitext(url.toLocalFile())[1].lower()
                    if ext in ['.png', '.jpg', '.jpeg', '.bmp', '.tiff']:
                        paths.append(url.toLocalFile())
            if paths:
                self.on_images(paths)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            paths, _ = QFileDialog.getOpenFileNames(
                self, "选择图片(可多选)", "", "Images (*.png *.jpg *.jpeg *.bmp *.tiff)"
            )
            if paths:
                self.on_images(paths)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("水果票据 - 批量版 (Fruit Invoice)")
        self.resize(1150, 800) # 稍微加宽一点以容纳明细列

        self.image_queue = []
        self.batch_results = []
        
        self.executor = ThreadPoolExecutor(max_workers=2)
        self.workers = []
        self.results_dict = {}
        self.processed_invoices = set()
        self.total_tasks = 0
        self.completed_tasks = 0

        self.init_ui()
        self.init_tray()
        self.init_hotkey()
        
        # 启动时在后台静默加载模型
        self.start_background_preload()

    def start_background_preload(self):
        self.preload_thread = QThread(self)
        self.preload_worker = PreloadWorker()
        self.preload_worker.moveToThread(self.preload_thread)
        
        self.preload_thread.started.connect(self.preload_worker.run)
        self.preload_worker.finished.connect(self.preload_thread.quit)
        self.preload_worker.finished.connect(self.preload_worker.deleteLater)
        self.preload_thread.finished.connect(self.preload_thread.deleteLater)
        
        self.preload_thread.start()

    def init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        bar = QHBoxLayout()
        self.btn_paste = QPushButton("粘贴截图")
        self.btn_paste.clicked.connect(self.paste_from_clipboard)
        self.btn_load = QPushButton("添加图片")
        self.btn_load.clicked.connect(self.load_files)
        self.btn_clear = QPushButton("清空列表")
        self.btn_clear.clicked.connect(self.clear_all)
        self.btn_ocr = QPushButton("开始批量识别")
        self.btn_ocr.clicked.connect(self.start_batch_ocr)
        self.btn_ocr.setEnabled(False)
        
        bar.addWidget(self.btn_paste)
        bar.addWidget(self.btn_load)
        bar.addWidget(self.btn_clear)
        bar.addWidget(self.btn_ocr)
        root.addLayout(bar)

        # 进度条与提示文字容器
        progress_layout = QHBoxLayout()
        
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

        out_bar = QHBoxLayout()
        self.fmt = QComboBox()
        self.fmt.addItems(["CSV (Excel友好)", "Markdown 表格", "纯文本"])
        self.fmt.currentIndexChanged.connect(self.refresh_preview)
        
        self.btn_copy = QPushButton("一键复制结果")
        self.btn_copy.clicked.connect(self.copy_result)
        self.btn_copy.setEnabled(False)
        
        self.btn_export = QPushButton("导出为 Excel")
        self.btn_export.clicked.connect(self.export_to_excel)
        self.btn_export.setEnabled(False)
        
        out_bar.addWidget(QLabel("导出格式："))
        out_bar.addWidget(self.fmt)
        out_bar.addStretch()
        out_bar.addWidget(self.btn_export)
        out_bar.addWidget(self.btn_copy)
        right_layout.addLayout(out_bar)

        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.itemDoubleClicked.connect(self.show_original_image)
        right_layout.addWidget(self.table, 1)

        self.text_preview = QTextEdit()
        self.text_preview.setReadOnly(True)
        self.text_preview.setVisible(False)
        right_layout.addWidget(self.text_preview, 1)

        splitter.addWidget(right_widget)
        splitter.setSizes([300, 850]) # 左侧稍微给窄一点，把空间留给明细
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
        if self.tray_icon.isVisible():
            self.hide()
            self.tray_icon.showMessage("水果票据", "已最小化到托盘，按 Ctrl+Shift+O 可快速呼出截图识别。", QSystemTrayIcon.Information, 3000)
            event.ignore()
        else:
            event.accept()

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
                item = QListWidgetItem(os.path.basename(p))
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
        paths, _ = QFileDialog.getOpenFileNames(self, "选择图片(可多选)", "", "Images (*.png *.jpg *.jpeg *.bmp *.tiff)")
        if paths:
            self.add_images_to_queue(paths)

    def start_batch_ocr(self):
        if not self.image_queue:
            return
        
        self.btn_ocr.setEnabled(False)
        self.btn_clear.setEnabled(False)
        self.btn_load.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.btn_export.setEnabled(False)
        
        self.batch_results.clear()
        self.results_dict.clear()
        self.processed_invoices.clear()
        self.list_queue.clearSelection()
        
        self.table.setColumnCount(len(BATCH_HEADERS))
        self.table.setHorizontalHeaderLabels(BATCH_HEADERS)
        self.table.setRowCount(0)

        self.total_tasks = len(self.image_queue)
        self.completed_tasks = 0
        
        # 判断引擎是否已加载
        if OCRWorker._ocr_instance is None:
            self.progress_bar.setRange(0, 0) 
            self.lbl_status.setText("⚡ 引擎正在加载中，请耐心等待...")
            self.lbl_status.setStyleSheet("color: #E67E22; font-weight: bold; font-size: 13px;")
        else:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setText(f"正在识别 0 / {self.total_tasks} ...")
            self.lbl_status.setStyleSheet("color: #3498DB; font-weight: bold; font-size: 13px;")
            
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(True)
        self.lbl_status.setVisible(True)

        self.workers.clear()
        self.statusBar().showMessage(f"正在分配多线程任务 (共 {self.total_tasks} 张)...")
        
        for index, img_path in enumerate(self.image_queue):
            worker = OCRWorker(img_path, index)
            worker.finished.connect(self.on_single_ocr_done)
            worker.error.connect(self.on_single_ocr_error)
            self.workers.append(worker)
            self.executor.submit(worker.run)

    def on_single_ocr_done(self, raw_result):
        index = raw_result.get("index", 0)
        img_path = self.image_queue[index]
        filename = os.path.basename(img_path)
        
        pairs = structure_text(raw_result["data"])
        row_data = [filename]
        
        is_low_conf = raw_result.get("avg_score", 1.0) < 0.85
        if is_low_conf:
            row_data[0] = f"⚠️ {filename}" 
        
        pair_dict = dict(pairs)
        for header in BATCH_HEADERS[1:-1]:
            row_data.append(pair_dict.get(header, ""))
        
        other_items = [f"{k}:{v}" for k, v in pairs if k not in BATCH_HEADERS[1:-1]]
        row_data.append("; ".join(other_items))
        
        # 查重逻辑：移除可能存在的长度异常标记，保证查重准确
        invoice_no = pair_dict.get("发票号码/单号", "")
        is_duplicate = False
        if invoice_no:
            clean_no = invoice_no.replace(" [⚠️长度异常]", "")
            if clean_no in self.processed_invoices:
                is_duplicate = True
            else:
                self.processed_invoices.add(clean_no)
                
        self.results_dict[index] = (row_data, is_low_conf, is_duplicate, img_path)
        
        self.completed_tasks += 1
        
        if self.progress_bar.maximum() == 0:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setStyleSheet("color: #3498DB; font-weight: bold; font-size: 13px;")
            self.statusBar().showMessage("AI 引擎加载完毕，正在高速识别...")
            
        self.lbl_status.setText(f"正在识别 {self.completed_tasks} / {self.total_tasks} ...")
        self.progress_bar.setValue(self.completed_tasks)
        
        if self.completed_tasks == self.total_tasks:
            self.on_batch_finished()

    def on_single_ocr_error(self, msg, index):
        img_path = self.image_queue[index]
        filename = os.path.basename(img_path)
        # 保证报错时行数据长度与表头一致
        self.results_dict[index] = ([filename, "识别失败", "", "", "", "", msg], True, False, img_path)
        
        self.completed_tasks += 1
        
        if self.progress_bar.maximum() == 0:
            self.progress_bar.setRange(0, self.total_tasks)
            self.lbl_status.setStyleSheet("color: #3498DB; font-weight: bold; font-size: 13px;")
            
        self.lbl_status.setText(f"正在识别 {self.completed_tasks} / {self.total_tasks} ...")
        self.progress_bar.setValue(self.completed_tasks)
        
        if self.completed_tasks == self.total_tasks:
            self.on_batch_finished()

    def on_batch_finished(self):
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
        
        dup_count = sum(1 for r in self.batch_results if r[2])
        if dup_count > 0:
            QMessageBox.warning(self, "警告", f"发现 {dup_count} 张重复发票！\n请在表格中查看黄色高亮行。")

    def refresh_preview(self):
        if not self.batch_results:
            return

        self.table.setVisible(True)
        self.text_preview.setVisible(False)
        
        self.table.setRowCount(len(self.batch_results))
        for i, (row, is_low_conf, is_duplicate, img_path) in enumerate(self.batch_results):
            for j, cell in enumerate(row):
                item = QTableWidgetItem(str(cell))
                
                if is_duplicate:
                    item.setBackground(QBrush(QColor("#FFF2CC")))
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                    
                if is_low_conf:
                    item.setForeground(Qt.red)
                    
                if j == 0:
                    item.setData(Qt.UserRole, img_path)
                    
                self.table.setItem(i, j, item)
        
        # 调整列宽，限制明细列不要过宽
        self.table.resizeColumnsToContents()
        detail_col_idx = BATCH_HEADERS.index("明细/备注")
        if self.table.columnWidth(detail_col_idx) > 250:
            self.table.setColumnWidth(detail_col_idx, 250)

        self.btn_copy.setEnabled(True)
        self.btn_export.setEnabled(True)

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
            
        file_path, _ = QFileDialog.getSaveFileName(self, "导出为 Excel", "发票台账.xlsx", "Excel 文件 (*.xlsx)")
        if not file_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "发票台账"

            ws.append(BATCH_HEADERS)
            header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
            
            for col_num, cell in enumerate(ws[1], 1):
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border

            duplicate_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
            for row_data, is_low_conf, is_duplicate, _ in self.batch_results:
                ws.append(row_data)
                row_idx = ws.max_row
                for cell in ws[row_idx]:
                    cell.border = border
                    if is_duplicate:
                        cell.fill = duplicate_fill
                    if is_low_conf:
                        cell.font = Font(color="FF0000")

            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                # 基础宽度，限制最大宽度，防止明细列拉得太长
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[column].width = min(adjusted_width, 40)

            wb.save(file_path)
            self.statusBar().showMessage(f"已成功导出至：{file_path}", 5000)
        except Exception as e:
            QMessageBox.critical(self, "导出失败", f"写入 Excel 时发生错误：\n{str(e)}")

    def show_original_image(self, item):
        if item.column() != 0:
            return
        
        img_path = item.data(Qt.UserRole)
        if not img_path or not os.path.exists(img_path):
            QMessageBox.warning(self, "错误", "未找到原始图片文件，可能已被移动或删除。")
            return

        dialog = QDialog(self)
        dialog.setWindowTitle(f"查看原图 - {os.path.basename(img_path)}")
        dialog.resize(800, 600)
        
        layout = QVBoxLayout(dialog)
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


def main():
    app = QApplication(sys.argv)
    
    icon_path = get_resource_path("app.ico")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))

    win = MainWindow()
    win.show()
    
    sys.exit(app.exec())

if __name__ == "__main__":
    main()