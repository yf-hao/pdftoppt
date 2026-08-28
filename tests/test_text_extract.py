from pathlib import Path

import fitz

from pdftoppt.model import Rect
from pdftoppt.text_extract import _text_z_order, extract_text_elements


PDF_PATH = Path("第4章.pdf")


def _trace(
    text: str,
    seqno: int,
    bbox: tuple[float, float, float, float],
) -> dict:
    return {
        "seqno": seqno,
        "bbox": bbox,
        "chars": [
            (ord(character), 0, 0, [bbox[0], bbox[1], bbox[2], bbox[3]])
            for character in text
        ],
    }


def test_text_z_order_prefers_exact_trace_over_overlapping_prefix() -> None:
    span_text = "单行注释：日常标注，简洁"
    trace = _trace(span_text, 19, (86.58, 234.26, 278.58, 250.26))
    overlapping_later_trace = _trace(
        f"{span_text}高效",
        50,
        (82.2, 230.63, 362.2, 250.63),
    )

    z_order = _text_z_order(
        Rect(86.58, 234.26, 278.58, 250.26),
        None,
        0,
        text_spans=[
            {
                "text": span_text,
                "bbox": [86.58, 234.26, 278.58, 250.26],
            }
        ],
        text_trace=[trace, overlapping_later_trace],
    )

    assert z_order == 19


def test_page_40_text_matches_structured_pdf_text() -> None:
    with fitz.open(PDF_PATH) as document:
        page = document[39]
        source_lines = [
            "".join(
                str(span.get("text", ""))
                for span in line.get("spans", [])
                if span.get("text")
            )
            for block in page.get_text("dict")["blocks"]
            if block.get("type") == 0
            for line in block.get("lines", [])
        ]
        elements = extract_text_elements(page, 40)

    model_lines = [
        "".join(run.text for run in line.runs)
        for element in elements
        for line in element.lines
    ]
    assert model_lines == source_lines


def test_page_40_preserves_code_role_styles_and_run_bboxes() -> None:
    with fitz.open(PDF_PATH) as document:
        elements = extract_text_elements(document[39], 40)

    code_elements = [element for element in elements if element.role == "code"]
    assert code_elements
    code_runs = [run for element in code_elements for line in element.lines for run in line.runs]
    assert all(run.bbox is not None for run in code_runs)
    assert len({run.color for run in code_runs}) > 1
    assert len({run.font_family for run in code_runs}) > 1


def test_page_21_keeps_overlay_code_above_background_code() -> None:
    with fitz.open(PDF_PATH) as document:
        elements = extract_text_elements(document[20], 21)

    by_id = {element.id: element for element in elements}
    assert by_id["page-21-text-7"].z_order < by_id["page-21-text-15"].z_order
    assert by_id["page-21-text-10"].z_order < by_id["page-21-text-15"].z_order
    assert by_id["page-21-text-16"].z_order > by_id["page-21-text-15"].z_order


def test_page_78_keeps_covered_bullets_behind_the_alert_panel() -> None:
    with fitz.open(PDF_PATH) as document:
        elements = extract_text_elements(document[77], 78)

    by_id = {element.id: element for element in elements}
    bullets = by_id["page-78-text-11"]
    alert_text = by_id["page-78-text-13"]
    assert all(
        line.z_order is not None and line.z_order < alert_text.z_order
        for line in bullets.lines
    )


def test_extracted_bullets_have_spaces_after_markers() -> None:
    with fitz.open(PDF_PATH) as document:
        elements = extract_text_elements(document[24], 25)

    bullet_lines = [
        line
        for element in elements
        for line in element.lines
        if "".join(run.text for run in line.runs).lstrip().startswith("▪")
    ]

    assert bullet_lines
    assert all(
        "".join(run.text for run in line.runs).lstrip().startswith("▪ ")
        for line in bullet_lines
    )
