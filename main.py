import sys
import os
from pathlib import Path

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QListWidget, QListWidgetItem, QFileDialog, QLabel,
    QProgressBar, QTabWidget, QTextEdit, QMessageBox, QCheckBox,
    QGroupBox, QGridLayout, QSpinBox, QAbstractItemView, QMenu,
    QStatusBar, QSplitter, QFrame, QComboBox, QLineEdit, QDialog,
    QDialogButtonBox, QFormLayout,
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QMutex
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QAction, QIcon

# Conversion engine (no PyQt dependency)
from converter import ConversionEngine, ConversionTask, detect_word_engine


class DropZoneList(QListWidget):
    """A QListWidget that supports drag-and-drop of files."""

    filesDropped = pyqtSignal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setAlternatingRowColors(True)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        files = []
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isfile(path):
                files.append(path)
        if files:
            self.filesDropped.emit(files)


class ConverterTab(QWidget):
    """Base tab for Word→PDF or PDF→Word conversion."""

    def __init__(self, parent, mode: str):
        super().__init__(parent)
        self.mode = mode
        self.parent_win = parent

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)

        # --- File list area ---
        file_group = QGroupBox("文件列表")
        file_layout = QVBoxLayout(file_group)

        btn_layout = QHBoxLayout()
        self.add_files_btn = QPushButton("添加文件")
        self.add_files_btn.clicked.connect(self.add_files)
        self.clear_btn = QPushButton("清空列表")
        self.clear_btn.clicked.connect(self.clear_list)
        self.remove_selected_btn = QPushButton("移除选中")
        self.remove_selected_btn.clicked.connect(self.remove_selected)

        btn_layout.addWidget(self.add_files_btn)
        btn_layout.addWidget(self.remove_selected_btn)
        btn_layout.addWidget(self.clear_btn)
        btn_layout.addStretch()
        file_layout.addLayout(btn_layout)

        self.file_list = DropZoneList()
        self.file_list.filesDropped.connect(self.on_files_dropped)
        self.file_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.file_list.customContextMenuRequested.connect(self.show_context_menu)
        file_layout.addWidget(self.file_list)

        info_layout = QHBoxLayout()
        self.file_count_label = QLabel("共 0 个文件")
        info_layout.addWidget(self.file_count_label)
        info_layout.addStretch()
        file_layout.addLayout(info_layout)

        layout.addWidget(file_group)

        # --- Options ---
        opts_group = QGroupBox("转换选项")
        opts_grid = QGridLayout(opts_group)

        self.overwrite_check = QCheckBox("覆盖已存在的文件")
        self.overwrite_check.setChecked(True)
        opts_grid.addWidget(self.overwrite_check, 0, 0)

        self.open_folder_check = QCheckBox("转换完成后打开输出文件夹")
        self.open_folder_check.setChecked(True)
        opts_grid.addWidget(self.open_folder_check, 0, 1)

        opts_grid.addWidget(QLabel("输出目录:"), 1, 0)
        out_layout = QHBoxLayout()
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setPlaceholderText("默认：源文件所在目录")
        out_layout.addWidget(self.output_dir_edit)
        browse_btn = QPushButton("浏览...")
        browse_btn.clicked.connect(self.browse_output_dir)
        out_layout.addWidget(browse_btn)
        opts_grid.addLayout(out_layout, 1, 1)

        layout.addWidget(opts_group)

        # --- Progress ---
        progress_group = QGroupBox("进度")
        progress_layout = QVBoxLayout(progress_group)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        progress_layout.addWidget(self.progress_bar)

        self.status_text = QTextEdit()
        self.status_text.setReadOnly(True)
        self.status_text.setMaximumHeight(120)
        progress_layout.addWidget(self.status_text)

        btn_row = QHBoxLayout()
        self.start_btn = QPushButton("开始转换")
        self.start_btn.setStyleSheet("background-color: #4CAF50; color: white; font-weight: bold; padding: 8px 24px;")
        self.start_btn.clicked.connect(self.start_conversion)

        self.stop_btn = QPushButton("停止")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self.stop_conversion)

        btn_row.addStretch()
        btn_row.addWidget(self.start_btn)
        btn_row.addWidget(self.stop_btn)
        btn_row.addStretch()

        progress_layout.addLayout(btn_row)
        layout.addWidget(progress_group)

    def add_files(self):
        if self.mode == "word2pdf":
            filter_str = "Word 文件 (*.docx *.doc);;所有文件 (*.*)"
        else:
            filter_str = "PDF 文件 (*.pdf);;所有文件 (*.*)"
        files, _ = QFileDialog.getOpenFileNames(self, "选择文件", "", filter_str)
        if files:
            self.add_file_paths(files)

    def on_files_dropped(self, files: list):
        self.add_file_paths(files)

    def add_file_paths(self, paths: list):
        """Add paths, deduplicate vs existing items."""
        existing = set()
        for i in range(self.file_list.count()):
            item = self.file_list.item(i)
            existing.add(item.data(Qt.ItemDataRole.UserRole))

        added = 0
        for p in paths:
            if p not in existing:
                ext = Path(p).suffix.lower()
                if self.mode == "word2pdf" and ext not in (".docx", ".doc"):
                    continue
                if self.mode == "pdf2word" and ext != ".pdf":
                    continue
                item = QListWidgetItem(Path(p).name)
                item.setData(Qt.ItemDataRole.UserRole, p)
                item.setToolTip(p)
                self.file_list.addItem(item)
                existing.add(p)
                added += 1
        self._update_count()

    def clear_list(self):
        self.file_list.clear()
        self._update_count()

    def remove_selected(self):
        for item in self.file_list.selectedItems():
            row = self.file_list.row(item)
            self.file_list.takeItem(row)
        self._update_count()

    def show_context_menu(self, pos):
        menu = QMenu()
        remove_action = QAction("移除选中", self)
        remove_action.triggered.connect(self.remove_selected)
        menu.addAction(remove_action)
        clear_action = QAction("清空列表", self)
        clear_action.triggered.connect(self.clear_list)
        menu.addAction(clear_action)
        menu.exec(self.file_list.viewport().mapToGlobal(pos))

    def browse_output_dir(self):
        folder = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if folder:
            self.output_dir_edit.setText(folder)

    def _update_count(self):
        count = self.file_list.count()
        self.file_count_label.setText(f"共 {count} 个文件")

    def _get_file_paths(self) -> list:
        paths = []
        for i in range(self.file_list.count()):
            item = self.file_list.item(i)
            paths.append(item.data(Qt.ItemDataRole.UserRole))
        return paths

    def get_tasks(self) -> list:
        """Build a list of ConversionTask from current UI state."""
        tasks = []
        output_dir = self.output_dir_edit.text().strip()
        for i in range(self.file_list.count()):
            item = self.file_list.item(i)
            src = item.data(Qt.ItemDataRole.UserRole)
            tasks.append(ConversionTask(
                source_path=src,
                mode=self.mode,
                output_dir=output_dir if output_dir else None,
                overwrite=self.overwrite_check.isChecked(),
            ))
        return tasks

    def start_conversion(self):
        tasks = self.get_tasks()
        if not tasks:
            QMessageBox.information(self, "提示", "请先添加文件。")
            return
        self.parent_win.run_conversion(self, tasks)

    def stop_conversion(self):
        self.parent_win.stop_conversion()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("批量 Word/PDF 互转工具")
        self.setMinimumSize(800, 600)

        self.engine = ConversionEngine()
        self.engine.progressUpdated.connect(self.on_progress)
        self.engine.statusMessage.connect(self.on_status)
        self.engine.finished.connect(self.on_finished)
        self.engine.fileStarted.connect(self.on_file_started)
        self.current_tab = None

        # Central widget
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)

        # Engine info banner
        self._detect_and_show_engine()

        # Tab widget
        self.tabs = QTabWidget()
        self.tab_w2p = ConverterTab(self, "word2pdf")
        self.tab_p2w = ConverterTab(self, "pdf2word")
        self.tabs.addTab(self.tab_w2p, "Word → PDF")
        self.tabs.addTab(self.tab_p2w, "PDF → Word")
        layout.addWidget(self.tabs)

        # Status bar
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_label = QLabel("就绪")
        self.status_bar.addWidget(self.status_label, 1)

        self._update_ui_idle()

    def run_conversion(self, tab: ConverterTab, tasks: list):
        self.current_tab = tab
        tab.progress_bar.setValue(0)
        tab.status_text.clear()
        tab.start_btn.setEnabled(False)
        tab.stop_btn.setEnabled(True)
        self.status_label.setText("正在转换...")
        self.engine.start_conversion(tasks, self.word_engine)

    def stop_conversion(self):
        self.engine.request_stop()
        self.on_status("正在停止...")

    def on_file_started(self, current: int, total: int, filename: str):
        if self.current_tab:
            self.current_tab.status_text.append(f"[{current}/{total}] 正在处理: {filename}")

    def on_progress(self, value: int):
        if self.current_tab:
            self.current_tab.progress_bar.setValue(value)

    def on_status(self, msg: str):
        if self.current_tab:
            self.current_tab.status_text.append(msg)
        self.status_label.setText(msg)

    def on_finished(self, success_count: int, fail_count: int, output_dir: str):
        self._update_ui_idle()
        open_folder = self.current_tab and self.current_tab.open_folder_check.isChecked()

        total = success_count + fail_count
        if fail_count == 0:
            self.on_status(f"✅ 转换完成！共 {total} 个文件，全部成功。")
        else:
            self.on_status(f"⚠️ 转换完成！成功 {success_count} 个，失败 {fail_count} 个（共 {total} 个）。")

        if open_folder and output_dir and os.path.isdir(output_dir):
            os.startfile(output_dir)

        QMessageBox.information(self, "转换完成",
            f"成功: {success_count} 个\n失败: {fail_count} 个\n总计: {total} 个")

    def _detect_and_show_engine(self):
        """Detect Word→PDF engine and show a banner."""
        engine = detect_word_engine()

        engine_names = {
            "word": "Microsoft Word",
            "wps": "WPS Office",
            "libreoffice": "LibreOffice",
            "none": "未检测到（请安装 Word / WPS / LibreOffice）",
        }
        colors = {
            "word": "#4CAF50",
            "wps": "#2196F3",
            "libreoffice": "#FF9800",
            "none": "#f44336",
        }
        label = QLabel(f"Word → PDF 引擎: {engine_names[engine]}")
        label.setStyleSheet(f"""
            background-color: {colors[engine]};
            color: white;
            padding: 6px 12px;
            font-size: 13px;
            font-weight: bold;
        """)
        self.engine_label = label
        # Insert at top of central layout
        central = self.centralWidget()
        central.layout().insertWidget(0, label)
        self.word_engine = engine

    def _update_ui_idle(self):
        self.tab_w2p.start_btn.setEnabled(True)
        self.tab_w2p.stop_btn.setEnabled(False)
        self.tab_p2w.start_btn.setEnabled(True)
        self.tab_p2w.stop_btn.setEnabled(False)
        self.status_label.setText("就绪")


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
