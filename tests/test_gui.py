import os

import pytest


os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
pytest.importorskip("PySide6")

from PySide6.QtWidgets import QApplication

from pdftoppt.gui import MainWindow


def test_gui_builds_conversion_options() -> None:
    app = QApplication.instance() or QApplication([])
    window = MainWindow()
    window.input_edit.setText("input.pdf")
    window.output_edit.setText("output.pptx")
    window.pages_edit.setText("7")

    options = window._options()

    assert options["input_path"] == "input.pdf"
    assert options["output_path"] == "output.pptx"
    assert options["page_spec"] == "7"
    window.close()
    app.processEvents()
