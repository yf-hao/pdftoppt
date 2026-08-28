from pathlib import Path

import fitz

from pdftoppt.fallback import materialize_fallbacks
from pdftoppt.model import FallbackMode, ImageElement, RasterElement, TableElement
from pdftoppt.pdf_model import page_to_model
from pdftoppt.table_ocr import recover_page_tables


PDF_PATH = Path("第4章.pdf")


def test_page_40_complex_paths_become_alpha_raster_regions() -> None:
    with fitz.open(PDF_PATH) as document:
        page = document[39]
        model = page_to_model(document, 40)
        fallback_model = materialize_fallbacks(page, model, scale=1.0)

    assert all(
        element.fallback_mode is FallbackMode.NONE
        for element in fallback_model.elements
        if not isinstance(element, RasterElement)
    )
    rasters = [element for element in fallback_model.elements if isinstance(element, RasterElement)]
    assert rasters
    assert all(element.image_data.startswith(b"\x89PNG") for element in rasters)
    assert all(element.source_elements for element in rasters)


def test_page_119_preserves_raster_table_for_visual_fidelity() -> None:
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 119)
        recovered, report = recover_page_tables(
            model,
            tessdata_dir=Path("artifacts/tessdata"),
        )

    assert report[0]["status"] == "preserved"
    assert report[0]["classification"] == "page_content_image"
    assert report[0]["reason"] == "dominant_page_image"
    assert any(element.id == "page-119-image-8681-0" for element in recovered.elements)
    assert not any(isinstance(element, TableElement) for element in recovered.elements)


def test_pages_130_and_131_preserve_raster_page_content() -> None:
    with fitz.open(PDF_PATH) as document:
        for page_number in (130, 131):
            model = page_to_model(document, page_number)
            recovered, report = recover_page_tables(
                model,
                tessdata_dir=Path("artifacts/tessdata"),
            )

            assert len(report) == 1
            assert report[0]["status"] == "preserved"
            assert report[0]["classification"] == "page_content_image"
            assert report[0]["reason"] == "dominant_page_image"
            assert any(
                isinstance(element, ImageElement)
                and element.id.startswith(f"page-{page_number}-image-")
                for element in recovered.elements
            )
            assert not any(isinstance(element, TableElement) for element in recovered.elements)
