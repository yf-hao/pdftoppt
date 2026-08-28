"""Build intermediate pages from PyMuPDF documents."""

from __future__ import annotations

import fitz

from .asset_extract import extract_asset_elements
from .model import DocumentModel, PageModel, Rect
from .text_extract import extract_text_elements


def page_to_model(document: fitz.Document, page_number: int) -> PageModel:
    """Extract one PDF page into the independent intermediate model."""
    if page_number < 1 or page_number > document.page_count:
        raise ValueError(
            f"page number out of range: {page_number}; valid range is 1-{document.page_count}"
        )
    page = document[page_number - 1]
    bbox_log = page.get_bboxlog()
    elements = [
        *extract_text_elements(page, page_number, bbox_log),
        *extract_asset_elements(document, page, page_number),
    ]
    elements.sort(key=lambda element: (element.z_order, element.id))
    return PageModel(
        index=page_number,
        width_pt=page.rect.width,
        height_pt=page.rect.height,
        rotation=page.rotation,
        crop_box=Rect(
            page.cropbox.x0,
            page.cropbox.y0,
            page.cropbox.x1,
            page.cropbox.y1,
        ),
        elements=elements,
    )


def pdf_to_model(path: str) -> DocumentModel:
    """Extract all pages from a PDF into a document model."""
    with fitz.open(path) as document:
        pages = [page_to_model(document, number) for number in range(1, document.page_count + 1)]
    return DocumentModel(source_path=path, pages=pages)
