from pathlib import Path
import shutil

import fitz
import pytest

from pdftoppt.layout_detect import (
    classify_raster_image,
    detect_arrows,
    detect_prompt_boxes,
    detect_table_candidates,
)
from pdftoppt.model import ImageElement
from pdftoppt.pdf_model import page_to_model
from pdftoppt.table_ocr import recover_page_tables


PDF_PATH = Path("第4章.pdf")
TESSDATA_DIR = Path("artifacts/tessdata")


def test_page_105_detects_raster_prediction_table_without_fake_text() -> None:
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 105)
    candidates = detect_table_candidates(model)
    assert candidates
    table = max(candidates, key=lambda candidate: candidate.bbox.width)
    assert table.rows == 3
    assert table.columns == 3
    assert table.source_image_id is not None
    assert table.reason == "raster_table_requires_text_recovery"


def test_page_40_detects_arrow_glyphs_and_prompt_backgrounds() -> None:
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 40)
    assert detect_arrows(model)
    assert detect_prompt_boxes(model)


def test_dominant_content_images_are_not_table_candidates() -> None:
    with fitz.open(PDF_PATH) as document:
        for page_number in (119, 130, 131):
            model = page_to_model(document, page_number)
            image = max(
                (
                    element
                    for element in model.elements
                    if isinstance(element, ImageElement)
                ),
                key=lambda element: element.bbox.width * element.bbox.height,
            )
            classification = classify_raster_image(image, model)
            assert classification.classification == "page_content_image"
            assert classification.area_ratio >= 0.5
            assert all(
                candidate.source_image_id != image.id
                for candidate in detect_table_candidates(model)
            )


@pytest.mark.skipif(
    shutil.which("tesseract") is None or not (TESSDATA_DIR / "chi_sim.traineddata").is_file(),
    reason="local Tesseract chi_sim data is not installed",
)
def test_page_105_recovers_raster_table_text_into_editable_cells() -> None:
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 105)
    recovered, report = recover_page_tables(model, tessdata_dir=TESSDATA_DIR)

    assert report
    assert report[0]["status"] == "fallback"
    assert any(element.id == report[0]["source_image_id"] for element in recovered.elements)
    texts = {cell["text"] for cell in report[0]["cells"]}
    assert {"代码", "预测输出", "原因", "animal.type", "animal.sound()"}.issubset(texts)
