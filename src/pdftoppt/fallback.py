"""Raster fallbacks for PDF effects that cannot map to native PPTX objects."""

from __future__ import annotations

from dataclasses import replace

import fitz

from .model import Element, FallbackMode, PageModel, RasterElement


def rasterize_element(
    page: fitz.Page,
    element: Element,
    *,
    scale: float = 2.0,
) -> RasterElement:
    """Render one unsupported element's page region with an alpha channel."""
    if scale <= 0:
        raise ValueError("raster scale must be positive")
    bbox = element.bbox
    clip = fitz.Rect(
        bbox.x0,
        bbox.y0,
        max(bbox.x1, bbox.x0 + 0.5),
        max(bbox.y1, bbox.y0 + 0.5),
    )
    pixmap = page.get_pixmap(
        matrix=fitz.Matrix(scale, scale),
        clip=clip,
        alpha=True,
    )
    return RasterElement(
        id=f"{element.id}-raster",
        bbox=bbox,
        z_order=element.z_order,
        opacity=element.opacity,
        source_ref=element.source_ref,
        confidence=element.confidence,
        fallback_mode=FallbackMode.ELEMENT,
        image_data=pixmap.tobytes("png"),
        reason="unsupported_native_mapping",
        source_elements=[element.id],
    )


def materialize_fallbacks(
    page: fitz.Page,
    page_model: PageModel,
    *,
    scale: float = 2.0,
) -> PageModel:
    """Replace marked elements with raster regions."""
    elements = list(page_model.elements)
    for element in page_model.elements:
        if element.fallback_mode is FallbackMode.NONE:
            continue
        raster = rasterize_element(page, element, scale=scale)
        elements = [
            candidate
            for candidate in elements
            if candidate.id != element.id
        ]
        elements.append(raster)
    elements.sort(key=lambda item: (item.z_order, item.id))
    return replace(page_model, elements=elements)
