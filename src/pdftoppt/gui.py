"""PySide6 desktop front end for the batch converter."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any, Sequence

from PySide6.QtCore import QObject, QThread, QUrl, Signal, Slot
from PySide6.QtGui import QAction, QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QProgressBar,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from .convert import ConversionResult, convert_pdf


class ConversionWorker(QObject):
    """Run conversion outside the GUI thread."""

    completed = Signal(object)
    failed = Signal(str)

    def __init__(self, options: dict[str, Any]) -> None:
        super().__init__()
        self.options = options

    @Slot()
    def run(self) -> None:
        try:
            result = convert_pdf(**self.options)
        except (OSError, RuntimeError, TypeError, ValueError) as error:
            self.failed.emit(f"{type(error).__name__}: {error}")
        else:
            self.completed.emit(result)


class MainWindow(QMainWindow):
    """Desktop interface for selecting and converting a PDF."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("pdftoppt")
        self.resize(760, 520)
        self.thread: QThread | None = None
        self.worker: ConversionWorker | None = None

        self.input_edit = QLineEdit()
        self.input_edit.setPlaceholderText("选择 PDF 文件")
        input_browse = QPushButton("浏览...")
        input_browse.clicked.connect(self._choose_input)

        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("输出 PPTX 文件")
        output_browse = QPushButton("浏览...")
        output_browse.clicked.connect(self._choose_output)

        self.pages_edit = QLineEdit()
        self.pages_edit.setPlaceholderText("留空表示全部，例如 1,7,40-41")
        self.tessdata_edit = QLineEdit()
        self.tessdata_edit.setPlaceholderText("可选：Tesseract tessdata 目录")
        tessdata_browse = QPushButton("浏览...")
        tessdata_browse.clicked.connect(self._choose_tessdata)

        self.confidence_spin = QDoubleSpinBox()
        self.confidence_spin.setRange(0.0, 1.0)
        self.confidence_spin.setSingleStep(0.05)
        self.confidence_spin.setValue(0.75)

        self.scale_spin = QSpinBox()
        self.scale_spin.setRange(1, 4)
        self.scale_spin.setValue(2)

        self.convert_button = QPushButton("开始转换")
        self.convert_button.clicked.connect(self._start_conversion)
        self.open_report_action = QAction("打开报告", self)
        self.open_report_action.triggered.connect(self._open_report)
        self.open_output_action = QAction("打开输出目录", self)
        self.open_output_action.triggered.connect(self._open_output_directory)
        self.menuBar().addAction(self.open_report_action)
        self.menuBar().addAction(self.open_output_action)

        self.progress = QProgressBar()
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.status_label = QLabel("就绪")
        self.log = QListWidget()

        form = QFormLayout()
        form.addRow("输入 PDF", self._row(self.input_edit, input_browse))
        form.addRow("输出 PPTX", self._row(self.output_edit, output_browse))
        form.addRow("页码范围", self.pages_edit)
        form.addRow("Tessdata", self._row(self.tessdata_edit, tessdata_browse))
        form.addRow("OCR 最低置信度", self.confidence_spin)
        form.addRow("降级渲染倍数", self.scale_spin)

        layout = QVBoxLayout()
        layout.addLayout(form)
        layout.addWidget(self.convert_button)
        layout.addWidget(self.progress)
        layout.addWidget(self.status_label)
        layout.addWidget(QLabel("转换记录"))
        layout.addWidget(self.log)
        container = QWidget()
        container.setLayout(layout)
        self.setCentralWidget(container)

    @staticmethod
    def _row(*widgets: QWidget) -> QWidget:
        container = QWidget()
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0, 0, 0, 0)
        for widget in widgets:
            layout.addWidget(widget)
        return container

    def _choose_input(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "选择 PDF", filter="PDF (*.pdf)")
        if path:
            self.input_edit.setText(path)
            if not self.output_edit.text():
                input_path = Path(path)
                self.output_edit.setText(
                    str(input_path.with_name(f"{input_path.stem}-converted.pptx"))
                )

    def _choose_output(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "选择输出 PPTX",
            filter="PowerPoint (*.pptx)",
        )
        if path:
            self.output_edit.setText(path)

    def _choose_tessdata(self) -> None:
        path = QFileDialog.getExistingDirectory(self, "选择 tessdata 目录")
        if path:
            self.tessdata_edit.setText(path)

    def _options(self) -> dict[str, Any]:
        input_path = self.input_edit.text().strip()
        output_path = self.output_edit.text().strip()
        if not input_path or not output_path:
            raise ValueError("请先选择输入 PDF 和输出 PPTX")
        return {
            "input_path": input_path,
            "output_path": output_path,
            "page_spec": self.pages_edit.text().strip() or None,
            "tessdata_dir": self.tessdata_edit.text().strip() or None,
            "minimum_confidence": self.confidence_spin.value(),
            "fallback_scale": float(self.scale_spin.value()),
        }

    def _start_conversion(self) -> None:
        try:
            options = self._options()
        except ValueError as error:
            QMessageBox.warning(self, "无法开始转换", str(error))
            return
        if self.thread is not None:
            return
        self.log.clear()
        self.status_label.setText("转换中...")
        self.progress.setRange(0, 0)
        self.convert_button.setEnabled(False)
        self.thread = QThread(self)
        self.worker = ConversionWorker(options)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.completed.connect(self._conversion_completed)
        self.worker.failed.connect(self._conversion_failed)
        self.worker.completed.connect(self.thread.quit)
        self.worker.failed.connect(self.thread.quit)
        self.thread.finished.connect(self._thread_finished)
        self.thread.start()

    @Slot(object)
    def _conversion_completed(self, result: ConversionResult) -> None:
        report = result.report
        for page in report.get("pages", []):
            fallback_count = page.get("fallback_count", 0)
            if fallback_count:
                self.log.addItem(
                    f"第 {page['page']} 页：降级 {fallback_count} 个对象"
                )
            for ocr in page.get("ocr", []):
                if ocr.get("status") != "replaced":
                    self.log.addItem(
                        f"第 {page['page']} 页：表格 OCR 回退，"
                        f"置信度 {ocr.get('confidence', 0):.3f}"
                    )
        self.log.addItem(f"报告：{result.report_path}")
        if result.success:
            self.status_label.setText(f"完成：{result.output_path}")
        else:
            self.status_label.setText("失败：请查看报告")
            for error in report.get("errors", []):
                self.log.addItem(f"错误：{error}")

    @Slot(str)
    def _conversion_failed(self, error: str) -> None:
        self.status_label.setText("失败")
        self.log.addItem(f"错误：{error}")

    @Slot()
    def _thread_finished(self) -> None:
        self.progress.setRange(0, 1)
        self.progress.setValue(1)
        self.convert_button.setEnabled(True)
        if self.thread is not None:
            self.thread.deleteLater()
        self.thread = None
        self.worker = None

    def _report_path(self) -> Path | None:
        output = self.output_edit.text().strip()
        return Path(output).with_suffix(".report.json") if output else None

    def _open_report(self) -> None:
        report = self._report_path()
        if report and report.is_file():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(report)))
        else:
            QMessageBox.information(self, "报告", "尚未找到转换报告")

    def _open_output_directory(self) -> None:
        output = self.output_edit.text().strip()
        directory = Path(output).parent if output else Path.cwd()
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(directory)))


def main(argv: Sequence[str] | None = None) -> int:
    """Launch the desktop application."""
    app = QApplication(list(argv) if argv is not None else sys.argv)
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
