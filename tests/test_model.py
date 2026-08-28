import pytest

from pdftoppt.model import (
    Color,
    DocumentModel,
    ImageElement,
    PageModel,
    Rect,
    ShapeElement,
    TableElement,
    TextElement,
    TextLine,
    TextRun,
    emu_to_pt,
    element_from_dict,
    pt_to_emu,
)


def test_point_emu_conversion() -> None:
    assert pt_to_emu(1) == 12_700
    assert abs(emu_to_pt(pt_to_emu(841.89)) - 841.89) < 0.001


def test_rect_rejects_inverted_bounds() -> None:
    with pytest.raises(ValueError, match="maximums"):
        Rect(10, 10, 5, 20)


def test_document_round_trip_preserves_elements_and_opacity() -> None:
    line = TextLine(
        bbox=Rect(10, 20, 100, 35),
        runs=[
            TextRun(
                text="class Pet",
                font_family="Source Code Pro",
                font_size_pt=12,
                color=Color(30, 100, 220),
                opacity=0.8,
                char_bboxes=(
                    Rect(10, 20, 20, 35),
                    Rect(20, 20, 30, 35),
                    Rect(30, 20, 40, 35),
                    Rect(40, 20, 50, 35),
                    Rect(50, 20, 60, 35),
                    Rect(60, 20, 70, 35),
                    Rect(70, 20, 80, 35),
                    Rect(80, 20, 90, 35),
                    Rect(90, 20, 100, 35),
                ),
            )
        ],
    )
    text = TextElement(
        id="text-1",
        bbox=Rect(10, 20, 100, 35),
        lines=[line],
        text_opacity=0.9,
    )
    shape = ShapeElement(
        id="shape-1",
        bbox=Rect(0, 0, 200, 100),
        fill_color=Color(255, 0, 0),
        fill_opacity=0.35,
        stroke_color=Color(0, 0, 0),
        stroke_opacity=0.7,
        stroke_width_pt=1.5,
    )
    image = ImageElement(
        id="image-1",
        bbox=Rect(20, 40, 80, 90),
        image_data=b"image",
        alpha_mask=b"mask",
        image_opacity=0.5,
    )
    document = DocumentModel(
        source_path="第4章.pdf",
        pages=[
            PageModel(
                index=1,
                width_pt=841.89,
                height_pt=473.563,
                elements=[text, shape, image],
            )
        ],
    )

    restored = DocumentModel.from_dict(document.to_dict())

    assert restored.to_dict() == document.to_dict()
    restored_shape = element_from_dict(shape.to_dict())
    assert isinstance(restored_shape, ShapeElement)
    assert restored_shape.fill_opacity == 0.35


def test_table_element_round_trip_preserves_ocr_cells() -> None:
    table = TableElement(
        id="table-1",
        bbox=Rect(0, 0, 300, 120),
        rows=2,
        columns=2,
        confidence=0.9,
        cells=[
            {
                "row": 0,
                "column": 0,
                "bbox": Rect(0, 0, 100, 40).to_dict(),
                "text": "代码",
                "confidence": 0.95,
            }
        ],
    )
    restored = element_from_dict(table.to_dict())

    assert isinstance(restored, TableElement)
    assert restored.to_dict() == table.to_dict()
