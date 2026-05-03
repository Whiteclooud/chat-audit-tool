from __future__ import annotations

import traceback
from pathlib import Path

from PyQt5 import QtCore, QtGui, QtWidgets

from detector_bridge import DetectionResult, find_default_rulebook, run_detection, runtime_directory


class DetectionWorker(QtCore.QThread):
    log_message = QtCore.pyqtSignal(str)
    completed = QtCore.pyqtSignal(object)
    failed = QtCore.pyqtSignal(str)

    def __init__(self, chat_file: str, rulebook_file: str, output_dir: str, parent=None) -> None:
        super().__init__(parent)
        self.chat_file = chat_file
        self.rulebook_file = rulebook_file
        self.output_dir = output_dir

    def run(self) -> None:
        try:
            result = run_detection(
                chat_file=self.chat_file,
                rulebook_file=self.rulebook_file,
                output_dir=self.output_dir,
                progress_callback=self.log_message.emit,
            )
        except Exception:
            self.failed.emit(traceback.format_exc())
            return

        self.completed.emit(result)


class MainWindow(QtWidgets.QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.worker = None
        self.last_result = None

        self.setWindowTitle("聊天异常筛查工具 V1")
        self.resize(860, 620)
        self._build_ui()
        self._apply_defaults()

    def _build_ui(self) -> None:
        central = QtWidgets.QWidget(self)
        layout = QtWidgets.QVBoxLayout(central)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        title = QtWidgets.QLabel("聊天异常筛查工具")
        title_font = QtGui.QFont()
        title_font.setPointSize(15)
        title_font.setBold(True)
        title.setFont(title_font)
        layout.addWidget(title)

        hint = QtWidgets.QLabel(
            "选择聊天记录 Excel 和输出目录后，点击“开始导出”生成异常结果。"
            "默认直接使用程序内置规则。若你想改用外部规则 Excel，可勾选后再选择文件。"
        )
        hint.setWordWrap(True)
        layout.addWidget(hint)

        form = QtWidgets.QGridLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(10)

        self.chat_edit = QtWidgets.QLineEdit()
        self.rulebook_edit = QtWidgets.QLineEdit()
        self.output_edit = QtWidgets.QLineEdit()
        self.use_external_rulebook_checkbox = QtWidgets.QCheckBox("使用外部规则 Excel")
        self.use_external_rulebook_checkbox.toggled.connect(self.update_rulebook_visibility)

        chat_button = QtWidgets.QPushButton("浏览...")
        chat_button.clicked.connect(self.choose_chat_file)
        self.rulebook_button = QtWidgets.QPushButton("浏览...")
        self.rulebook_button.clicked.connect(self.choose_rulebook_file)
        output_button = QtWidgets.QPushButton("浏览...")
        output_button.clicked.connect(self.choose_output_dir)

        form.addWidget(QtWidgets.QLabel("聊天记录 Excel"), 0, 0)
        form.addWidget(self.chat_edit, 0, 1)
        form.addWidget(chat_button, 0, 2)

        self.rulebook_label = QtWidgets.QLabel("规则 Excel")
        form.addWidget(self.use_external_rulebook_checkbox, 1, 0, 1, 3)
        form.addWidget(self.rulebook_label, 2, 0)
        form.addWidget(self.rulebook_edit, 2, 1)
        form.addWidget(self.rulebook_button, 2, 2)

        form.addWidget(QtWidgets.QLabel("输出目录"), 3, 0)
        form.addWidget(self.output_edit, 3, 1)
        form.addWidget(output_button, 3, 2)

        layout.addLayout(form)

        action_row = QtWidgets.QHBoxLayout()
        self.start_button = QtWidgets.QPushButton("开始导出")
        self.start_button.clicked.connect(self.start_detection)
        self.open_output_button = QtWidgets.QPushButton("打开输出目录")
        self.open_output_button.clicked.connect(self.open_output_directory)
        self.open_output_button.setEnabled(False)

        action_row.addWidget(self.start_button)
        action_row.addWidget(self.open_output_button)
        action_row.addStretch(1)
        layout.addLayout(action_row)

        self.progress_bar = QtWidgets.QProgressBar()
        self.progress_bar.setRange(0, 1)
        self.progress_bar.setValue(0)
        layout.addWidget(self.progress_bar)

        self.summary_label = QtWidgets.QLabel("等待开始。")
        self.summary_label.setWordWrap(True)
        layout.addWidget(self.summary_label)

        self.log_edit = QtWidgets.QPlainTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setPlaceholderText("运行日志会显示在这里。")
        layout.addWidget(self.log_edit, stretch=1)

        self.setCentralWidget(central)

    def _apply_defaults(self) -> None:
        default_rulebook = find_default_rulebook()
        if default_rulebook is not None:
            self.rulebook_edit.setText(str(default_rulebook))
        else:
            self.rulebook_edit.setPlaceholderText("请选择外部规则 Excel")

        self.output_edit.setText(str(runtime_directory()))
        self.use_external_rulebook_checkbox.setChecked(False)
        self.update_rulebook_visibility(False)
        self.append_log("界面已启动。")
        if default_rulebook is None:
            self.append_log("默认使用程序内置规则。当前未找到可复用的外部规则文件。")
        else:
            self.append_log("默认使用程序内置规则。")
            self.append_log(f"如需改用外部规则，已自动定位可选文件: {default_rulebook}")

    def update_rulebook_visibility(self, checked: bool) -> None:
        self.rulebook_label.setVisible(checked)
        self.rulebook_edit.setVisible(checked)
        self.rulebook_button.setVisible(checked)

    def append_log(self, message: str) -> None:
        self.log_edit.appendPlainText(message)

    def choose_chat_file(self) -> None:
        start_dir = self.chat_edit.text().strip() or self.output_edit.text().strip() or str(runtime_directory())
        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "选择聊天记录 Excel",
            start_dir,
            "Excel Files (*.xlsx)",
        )
        if file_path:
            self.chat_edit.setText(file_path)

    def choose_rulebook_file(self) -> None:
        start_dir = self.rulebook_edit.text().strip() or str(runtime_directory())
        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self,
            "选择规则 Excel",
            start_dir,
            "Excel Files (*.xlsx)",
        )
        if file_path:
            self.rulebook_edit.setText(file_path)

    def choose_output_dir(self) -> None:
        start_dir = self.output_edit.text().strip() or self.chat_edit.text().strip() or str(runtime_directory())
        directory = QtWidgets.QFileDialog.getExistingDirectory(self, "选择输出目录", start_dir)
        if directory:
            self.output_edit.setText(directory)

    def validate_form(self) -> bool:
        chat_file = self.chat_edit.text().strip()
        output_dir = self.output_edit.text().strip()

        if not chat_file:
            QtWidgets.QMessageBox.warning(self, "缺少文件", "请选择聊天记录 Excel。")
            return False
        if not output_dir:
            QtWidgets.QMessageBox.warning(self, "缺少目录", "请选择输出目录。")
            return False
        if self.use_external_rulebook_checkbox.isChecked():
            rulebook_file = self.rulebook_edit.text().strip()
            if not rulebook_file:
                QtWidgets.QMessageBox.warning(self, "缺少文件", "已勾选外部规则，请选择规则 Excel。")
                return False
            if not Path(rulebook_file).expanduser().exists():
                QtWidgets.QMessageBox.warning(self, "规则文件不存在", "当前填写的规则 Excel 不存在，请修正路径。")
                return False
        return True

    def set_busy(self, busy: bool) -> None:
        self.start_button.setEnabled(not busy)
        self.open_output_button.setEnabled((not busy) and self.last_result is not None)
        if busy:
            self.progress_bar.setRange(0, 0)
        else:
            self.progress_bar.setRange(0, 1)
            self.progress_bar.setValue(1)

    def start_detection(self) -> None:
        if not self.validate_form():
            return

        self.last_result = None
        self.set_busy(True)
        self.summary_label.setText("正在导出，请稍候...")
        self.log_edit.clear()
        self.append_log("开始执行检测。")

        self.worker = DetectionWorker(
            chat_file=self.chat_edit.text().strip(),
            rulebook_file=self.rulebook_edit.text().strip() if self.use_external_rulebook_checkbox.isChecked() else "",
            output_dir=self.output_edit.text().strip(),
            parent=self,
        )
        self.worker.log_message.connect(self.append_log)
        self.worker.completed.connect(self.on_detection_completed)
        self.worker.failed.connect(self.on_detection_failed)
        self.worker.start()

    def on_detection_completed(self, result: DetectionResult) -> None:
        self.last_result = result
        self.set_busy(False)
        self.summary_label.setText(
            f"导出完成（布局: {result.detected_layout}）："
            f"异常玩家 {result.suspicious_sender_count} 个，"
            f"异常对话 {result.suspicious_row_count} 行；"
            f"高置信玩家 {result.high_confidence_sender_count} 个，"
            f"高置信对话 {result.high_confidence_row_count} 行。"
        )
        self.append_log(f"规则来源: {result.rule_source}")
        self.append_log(f"完整异常玩家结果: {result.senders_output}")
        self.append_log(f"完整异常对话结果: {result.rows_output}")
        self.append_log(f"高置信异常玩家结果: {result.high_confidence_senders_output}")
        self.append_log(f"高置信异常对话结果: {result.high_confidence_rows_output}")
        QtWidgets.QMessageBox.information(self, "导出完成", self.summary_label.text())

    def on_detection_failed(self, error_text: str) -> None:
        self.last_result = None
        self.set_busy(False)
        self.summary_label.setText("导出失败，请查看日志。")
        self.append_log(error_text)
        QtWidgets.QMessageBox.critical(self, "导出失败", "处理过程中出现错误，请查看日志。")

    def open_output_directory(self) -> None:
        output_dir = self.output_edit.text().strip()
        if not output_dir:
            return
        QtGui.QDesktopServices.openUrl(QtCore.QUrl.fromLocalFile(output_dir))


def main() -> int:
    app = QtWidgets.QApplication([])
    window = MainWindow()
    window.show()
    return app.exec_()
