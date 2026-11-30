import sys
from pathlib import Path

from PySide6.QtCore import Qt, QThread
from PySide6.QtGui import QPixmap, QAction, QKeySequence, QGuiApplication
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem,
    QComboBox, QTextEdit, QFileDialog, QMessageBox, QAbstractItemView
)

from ocr_worker import OCRWorker
from structurer import structure_text
from formats import to_markdown, to_csv


class DropArea(QLabel):
    def __init__(self, on_image):
        super().__init__("拖入图片，或按 Ctrl+V 粘贴截图")
        self.setAlignment(Qt.AlignCenter)
        self.setAcceptDrops(True)
        self.on_image = on_image
        self.setStyleSheet("border: 2px dashed #aaa; padding: 40px; color: #666;")

    def dragEnterEvent(self, e):
        if e.mimeData().hasImage() or e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        if e.mimeData().hasImage():
            self.on_image(e.mimeData().imageData())
        elif e.mimeData().hasUrls():
            for url in e.mimeData().urls():
                if url.isLocalFile():
                    self.on_image(str(url.toLocalFile()))
                    break

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            path, _ = QFileDialog.getOpenFileName(
                self, "选择图片", "", "Images (*.png *.jpg *.jpeg *.bmp *.tiff)"
            )
            if path:
                self.on_image(path)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Offline OCR -> Paste")
        self.resize(980, 720)

        self.current_image = None
        self.worker = None
        self.thread = None
        self.result_lines = []
        self.table_data = None

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        bar = QHBoxLayout()
        self.btn_paste = QPushButton("粘贴截图 (Ctrl+V)")
        self.btn_paste.clicked.connect(self.paste_from_clipboard)
        self.btn_load = QPushButton("打开图片")
        self.btn_load.clicked.connect(self.load_file)
        self.btn_ocr = QPushButton("开始识别")
        self.btn_ocr.clicked.connect(self.run_ocr)
        self.btn_ocr.setEnabled(False)
        bar.addWidget(self.btn_paste)
        bar.addWidget(self.btn_load)
        bar.addWidget(self.btn_ocr)
        root.addLayout(bar)

        self.drop = DropArea(self.set_image)
        root.addWidget(self.drop, 2)

        out_bar = QHBoxLayout()
        self.fmt = QComboBox()
        self.fmt.addItems(["Markdown 表格", "CSV", "纯文本"])
        self.fmt.currentIndexChanged.connect(self.refresh_preview)
        self.btn_copy = QPushButton("一键复制")
        self.btn_copy.clicked.connect(self.copy_result)
        self.btn_copy.setEnabled(False)
        out_bar.addWidget(QLabel("输出："))
        out_bar.addWidget(self.fmt)
        out_bar.addStretch()
        out_bar.addWidget(self.btn_copy)
        root.addLayout(out_bar)

        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        root.addWidget(self.table, 3)

        self.text_preview = QTextEdit()
        self.text_preview.setReadOnly(True)
        self.text_preview.setVisible(False)
        root.addWidget(self.text_preview, 3)

        paste_act = QAction(self)
        paste_act.setShortcut(QKeySequence.Paste)
        paste_act.triggered.connect(self.paste_from_clipboard)
        self.addAction(paste_act)

    def set_image(self, image):
        if isinstance(image, str):
            pix = QPixmap(image)
            if pix.isNull():
                QMessageBox.warning(self, "错误", "无法加载图片")
                return
            self.current_image = image
        else:
            pix = QPixmap.fromImage(image)
            tmp = Path.home() / ".ocr_paste_tmp.png"
            pix.save(str(tmp))
            self.current_image = str(tmp)

        scaled = pix.scaled(760, 380, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        self.drop.setPixmap(scaled)
        self.btn_ocr.setEnabled(True)
        self.btn_copy.setEnabled(False)
        self.table.clear()
        self.table_data = None
        self.result_lines = []

    def paste_from_clipboard(self):
        img = QGuiApplication.clipboard().image()
        if not img.isNull():
            self.set_image(img)
        else:
            QMessageBox.information(self, "提示", "剪贴板中没有图片")

    def load_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择图片", "", "Images (*.png *.jpg *.jpeg *.bmp *.tiff)"
        )
        if path:
            self.set_image(path)

    def run_ocr(self):
        if not self.current_image:
            return
        self.btn_ocr.setEnabled(False)
        self.btn_copy.setEnabled(False)
        self.thread = QThread(self)
        self.worker = OCRWorker(self.current_image)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self.on_ocr_done)
        self.worker.error.connect(self.on_ocr_error)
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)
        self.thread.start()

    def on_ocr_done(self, raw_result):
        self.btn_ocr.setEnabled(True)
        if raw_result["type"] == "table":
            self.table_data = raw_result["data"]
            self.result_lines = []
        else:
            self.result_lines = structure_text(raw_result["data"])
            self.table_data = None
        self.refresh_preview()
        self.btn_copy.setEnabled(True)

    def on_ocr_error(self, msg):
        self.btn_ocr.setEnabled(True)
        QMessageBox.critical(self, "识别失败", msg)

    def refresh_preview(self):
        if self.table_data is not None:
            rows = self.table_data
            self.table.setVisible(True)
            self.text_preview.setVisible(False)
            self.table.setRowCount(len(rows))
            self.table.setColumnCount(max(len(r) for r in rows) if rows else 0)
            for i, row in enumerate(rows):
                for j, cell in enumerate(row):
                    self.table.setItem(i, j, QTableWidgetItem(str(cell)))
            self.table.resizeColumnsToContents()
            return

        self.table.setVisible(False)
        self.text_preview.setVisible(True)
        mode = self.fmt.currentText()
        if mode == "纯文本":
            self.text_preview.setPlainText("\n".join(f"{k}: {v}" for k, v in self.result_lines))
        else:
            self.text_preview.setPlainText(self.render_table_from_lines())

    def render_table_from_lines(self):
        pairs = self.result_lines
        if not pairs:
            return ""
        if self.fmt.currentText() == "Markdown 表格":
            return to_markdown([["字段", "值"]] + [[k, v] for k, v in pairs])
        if self.fmt.currentText() == "CSV":
            return to_csv([["字段", "值"]] + [[k, v] for k, v in pairs])
        return "\n".join(f"{k}\t{v}" for k, v in pairs)

    def copy_result(self):
        import pyperclip
        if self.table_data is not None:
            rows = self.table_data
            mode = self.fmt.currentText()
            if mode == "CSV":
                text = to_csv(rows)
            elif mode == "纯文本":
                text = "\n".join("\t".join(str(c) for c in r) for r in rows)
            else:
                text = to_markdown(rows)
        else:
            mode = self.fmt.currentText()
            if mode == "纯文本":
                text = "\n".join(f"{k}: {v}" for k, v in self.result_lines)
            elif mode == "CSV":
                text = to_csv([["字段", "值"]] + [[k, v] for k, v in self.result_lines])
            else:
                text = to_markdown([["字段", "值"]] + [[k, v] for k, v in self.result_lines])
        pyperclip.copy(text)
        self.statusBar().showMessage("已复制，可直接粘贴到 Excel / 飞书 / Notion", 3000)


def main():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()