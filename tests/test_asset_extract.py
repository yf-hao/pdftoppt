from pathlib import Path

import fitz

from pdftoppt.asset_extract import extract_asset_elements
from pdftoppt.model import ImageElement, ShapeElement


PDF_PATH = Path("第4章.pdf")


def test_representative_pages_extract_images_shapes_and_masks() -> None:
    with fitz.open(PDF_PATH) as document:
        page_one = extract_asset_elements(document, document[0], 1)
        page_forty = extract_asset_elements(document, document[39], 40)
        page_one_images = [element for element in page_one if isinstance(element, ImageElement)]
        page_forty_shapes = [element for element in page_forty if isinstance(element, ShapeElement)]

    assert len(page_one_images) == 3
    assert all(element.image_data for element in page_one_images)
    assert sum(element.alpha_mask is not None for element in page_one_images) >= 2
    assert len(page_forty_shapes) == 31
    assert len({element.z_order for element in page_forty_shapes}) > 1
    assert any(element.fallback_mode.value == "element" for element in page_forty_shapes)


def test_transparency_is_preserved_as_shape_attributes() -> None:
    with fitz.open(PDF_PATH) as document:
        elements = extract_asset_elements(document, document[6], 7)

    shapes = [element for element in elements if isinstance(element, ShapeElement)]
    assert any(
        element.fill_color is not None and 0 < element.fill_opacity < 1
        for element in shapes
    )
    assert all(0 <= element.fill_opacity <= 1 for element in shapes)
    assert all(0 <= element.stroke_opacity <= 1 for element in shapes)
