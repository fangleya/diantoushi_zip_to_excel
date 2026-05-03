import sys

from PySide6.QtCore import QSettings, Qt, QThread, Signal
from PySide6.QtGui import QFont, QIcon, QStandardItem, QStandardItemModel
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListView,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from paths import icon_path, template_path
from processor import process_archives


class DropListView(QListView):
    """QListView that accepts zip/rar file drops."""

    files_added = Signal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setDragDropMode(QListView.DragDropMode.InternalMove)
        self.setSelectionMode(QListView.SelectionMode.ExtendedSelection)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                path = url.toLocalFile()
                if path.lower().endswith((".zip", ".rar")):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            files = []
            for url in event.mimeData().urls():
                path = url.toLocalFile()
                if path.lower().endswith((".zip", ".rar")):
                    files.append(path)
            if files:
                self.files_added.emit(files)
                event.acceptProposedAction()
                return
        event.ignore()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Delete:
            self._remove_selected()
        else:
            super().keyPressEvent(event)

    def _remove_selected(self):
        model = self.model()
        if model is None:
            return
        indexes = self.selectedIndexes()
        for idx in sorted(indexes, key=lambda x: x.row(), reverse=True):
            model.removeRow(idx.row())


class WorkerThread(QThread):
    log_signal = Signal(str)
    finished_signal = Signal()

    def __init__(self, archive_paths: list[str], output_dir: str, template_path: str):
        super().__init__()
        self.archive_paths = archive_paths
        self.output_dir = output_dir
        self.template_path = template_path

    def run(self):
        process_archives(
            self.archive_paths,
            self.output_dir,
            self._log,
            self.template_path,
        )
        self.finished_signal.emit()

    def _log(self, msg: str):
        self.log_signal.emit(msg)


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("买家秀数据 → Excel 转换工具")
        self.setWindowIcon(QIcon(str(icon_path())))
        self.resize(720, 560)
        self._settings = QSettings("DTS", "ZipToExcel")
        self._worker: WorkerThread | None = None
        self._setup_ui()
        self._load_settings()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(8)

        # --- Archive list ---
        layout.addWidget(QLabel("压缩包列表（支持拖拽 .zip / .rar 文件）:"))

        self._list_model = QStandardItemModel()
        self.list_view = DropListView()
        self.list_view.setModel(self._list_model)
        self.list_view.files_added.connect(self._on_files_added)
        layout.addWidget(self.list_view, stretch=1)

        # --- Output directory ---
        dir_layout = QHBoxLayout()
        dir_layout.addWidget(QLabel("输出目录:"))
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("选择或输入输出目录...")
        dir_layout.addWidget(self.output_edit, stretch=1)
        browse_btn = QPushButton("浏览...")
        browse_btn.clicked.connect(self._browse_output_dir)
        dir_layout.addWidget(browse_btn)
        layout.addLayout(dir_layout)

        # --- Buttons ---
        btn_layout = QHBoxLayout()
        self.run_btn = QPushButton("开始运行")
        self.run_btn.clicked.connect(self._on_run)
        btn_layout.addWidget(self.run_btn)

        clear_btn = QPushButton("清空列表")
        clear_btn.clicked.connect(self._on_clear_list)
        btn_layout.addWidget(clear_btn)

        remove_btn = QPushButton("移除选中")
        remove_btn.clicked.connect(self._on_remove_selected)
        btn_layout.addWidget(remove_btn)

        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        # --- Log output ---
        layout.addWidget(QLabel("处理日志:"))
        self.log_edit = QTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setFont(QFont("Microsoft YaHei", 9))
        layout.addWidget(self.log_edit, stretch=1)

    def _load_settings(self):
        last_dir = self._settings.value("output_dir", "")
        if last_dir:
            self.output_edit.setText(str(last_dir))

    def _save_settings(self):
        self._settings.setValue("output_dir", self.output_edit.text())

    def _browse_output_dir(self):
        path = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if path:
            self.output_edit.setText(path)
            self._save_settings()

    def _on_files_added(self, files: list[str]):
        existing = self._get_all_paths()
        added = 0
        for f in files:
            if f not in existing:
                self._list_model.appendRow(QStandardItem(f))
                added += 1
        if added:
            self._log(f"已添加 {added} 个文件")

    def _get_all_paths(self) -> set[str]:
        result = set()
        for i in range(self._list_model.rowCount()):
            item = self._list_model.item(i)
            if item:
                result.add(item.text())
        return result

    def _on_clear_list(self):
        self._list_model.removeRows(0, self._list_model.rowCount())
        self._log("已清空列表")

    def _on_remove_selected(self):
        self.list_view._remove_selected()

    def _on_run(self):
        if self._worker and self._worker.isRunning():
            self._log("[提示] 正在处理中，请等待...")
            return

        paths = list(self._get_all_paths())
        if not paths:
            self._log("[错误] 请先添加压缩包文件")
            return

        output_dir = self.output_edit.text().strip()
        if not output_dir:
            self._log("[错误] 请选择输出目录")
            return

        self._save_settings()

        template = str(template_path())

        self.run_btn.setEnabled(False)
        self._log("=" * 40)
        self._log("开始处理...")

        self._worker = WorkerThread(paths, output_dir, template)
        self._worker.log_signal.connect(self._log)
        self._worker.finished_signal.connect(self._on_finished)
        self._worker.start()

    def _on_finished(self):
        self.run_btn.setEnabled(True)
        self._log("处理完毕。")

    def _log(self, msg: str):
        self.log_edit.append(msg)
        scrollbar = self.log_edit.verticalScrollBar()
        if scrollbar:
            scrollbar.setValue(scrollbar.maximum())


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    win = MainWindow()
    win.show()
    sys.exit(app.exec())
