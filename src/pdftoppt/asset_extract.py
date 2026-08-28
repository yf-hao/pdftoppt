"""Extract images and vector drawings into the intermediate model."""

from __future__ import annotations

import io
import math
from collections.abc import Iterable
from typing import Any

import fitz
from PIL import Image

from .model import (
    Color,
    Element,
    FallbackMode,
    ImageElement,
    Rect,
    ShapeElement,
)


def _rect(value: Any) -> Rect:
    if len(value) != 4:
        raise ValueError("PDF object does not contain a four-value bbox")
    return Rect(*[float(item) for item in value])


def _color(value: Any) -> Color | None:
    if value is None:
        return None
    values = tuple(max(0, min(255, round(float(item) * 255))) for item in value)
    if len(values) != 3:
        raise ValueError("only RGB drawing colors are supported")
    return Color(*values)


def _point(value: Any) -> list[float]:
    return [round(float(value.x), 3), round(float(value.y), 3)]


def _path_item(item: tuple[Any, ...]) -> dict[str, Any]:
    operation = str(item[0])
    if operation == "l":
        return {
            "op": operation,
            "start": _point(item[1]),
            "end": _point(item[2]),
        }
    if operation == "c":
        return {
            "op": operation,
            "points": [_point(point) for point in item[1:]],
        }
    if operation == "re":
        return {
            "op": operation,
            "bbox": _rect(item[1]).to_dict(),
            "orientation": int(item[2]),
        }
    if operation == "qu":
        return {
            "op": operation,
            "points": [_point(point) for point in item[1]],
        }
    return {
        "op": operation,
        "raw": [str(value) for value in item[1:]],
    }


def _image_z_order(
    bbox: Rect,
    bbox_log: list[tuple[Any, ...]] | None,
    occurrence_index: int,
) -> int:
    if bbox_log:
        matching = [
            index
            for index, entry in enumerate(bbox_log)
            if entry
            and entry[0] == "fill-image"
            and len(entry) > 1
            and all(abs(float(a) - float(b)) < 0.01 for a, b in zip(entry[1], bbox.to_dict().values()))
        ]
        if matching:
            return matching[min(occurrence_index, len(matching) - 1)]
    return occurrence_index


def _rotation_from_transform(transform: Iterable[Any] | None) -> float:
    if not transform:
        return 0.0
    values = [float(value) for value in transform]
    if len(values) < 2:
        return 0.0
    return math.degrees(math.atan2(values[1], values[0]))


def _combine_alpha(image_data: bytes, mask_data: bytes) -> bytes:
    with Image.open(io.BytesIO(image_data)) as image, Image.open(
        io.BytesIO(mask_data)
    ) as mask:
        rgba = image.convert("RGBA")
        alpha = mask.convert("L")
        if rgba.size != alpha.size:
            raise ValueError(
                f"image and soft mask dimensions differ: {rgba.size} != {alpha.size}"
            )
        rgba.putalpha(alpha)
        output = io.BytesIO()
        rgba.save(output, format="PNG")
        return output.getvalue()


def extract_image_elements(
    document: fitz.Document,
    page: fitz.Page,
    page_number: int,
    bbox_log: list[tuple[Any, ...]] | None = None,
) -> list[ImageElement]:
    """Extract image occurrences, including soft masks when available."""
    if page_number < 1:
        raise ValueError("page_number must be positive")
    image_info = page.get_image_info(xrefs=True)
    full_images = page.get_images(full=True)
    soft_masks = {
        int(image[0]): int(image[1])
        for image in full_images
        if image[0] and image[1]
    }
    occurrences: dict[int, int] = {}
    elements: list[ImageElement] = []
    for item in image_info:
        xref = int(item.get("xref", 0))
        if not xref:
            raise ValueError(f"page {page_number} image has no xref")
        occurrence_index = occurrences.get(xref, 0)
        occurrences[xref] = occurrence_index + 1
        extracted = document.extract_image(xref)
        image_data = bytes(extracted["image"])
        alpha_mask: bytes | None = None
        fallback_mode = FallbackMode.NONE
        smask_xref = soft_masks.get(xref)
        if smask_xref:
            mask_extracted = document.extract_image(smask_xref)
            alpha_mask = bytes(mask_extracted["image"])
            try:
                image_data = _combine_alpha(image_data, alpha_mask)
            except (OSError, ValueError) as error:
                fallback_mode = FallbackMode.ELEMENT
                image_data = bytes(extracted["image"])
                if not alpha_mask:
                    raise ValueError(
                        f"page {page_number} image {xref} mask is empty"
                    ) from error
        bbox = _rect(item["bbox"])
        transform = (
            tuple(float(value) for value in item["transform"])
            if item.get("transform")
            else None
        )
        elements.append(
            ImageElement(
                id=f"page-{page_number}-image-{xref}-{occurrence_index}",
                bbox=bbox,
                rotation=_rotation_from_transform(transform),
                z_order=_image_z_order(bbox, bbox_log, occurrence_index),
                source_ref=f"page/{page_number}/image/{xref}",
                confidence=1.0,
                fallback_mode=fallback_mode,
                image_data=image_data,
                source_xref=xref,
                transform=transform,
                alpha_mask=alpha_mask,
            )
        )
    return elements


def _shape_type(items: list[dict[str, Any]]) -> str:
    operations = [item["op"] for item in items]
    if operations == ["re"]:
        return "rectangle"
    if operations == ["l"]:
        return "line"
    if operations in (
        ["l", "c", "l", "c", "l", "c", "l", "c"],
        ["c", "l", "c", "l", "c", "l", "c", "l"],
    ):
        return "rounded_rectangle"
    return "path"


def extract_shape_elements(
    page: fitz.Page,
    page_number: int,
) -> list[ShapeElement]:
    """Extract drawings and preserve their geometry, styles, and opacity."""
    if page_number < 1:
        raise ValueError("page_number must be positive")
    elements: list[ShapeElement] = []
    for drawing_index, drawing in enumerate(page.get_drawings()):
        items = [_path_item(item) for item in drawing.get("items", [])]
        if not items:
            continue
        fill_color = _color(drawing.get("fill"))
        stroke_color = _color(drawing.get("color"))
        fill_opacity = (
            float(drawing.get("fill_opacity", 1.0))
            if fill_color is not None
            else 0.0
        )
        stroke_opacity = (
            float(drawing.get("stroke_opacity", 1.0))
            if stroke_color is not None
            else 0.0
        )
        shape_type = _shape_type(items)
        unsupported = shape_type not in {"rectangle", "line", "rounded_rectangle"} or any(
            item["op"] not in {"l", "c", "re", "qu"} for item in items
        )
        elements.append(
            ShapeElement(
                id=f"page-{page_number}-drawing-{drawing_index}",
                bbox=_rect(drawing["rect"]),
                z_order=int(drawing["seqno"])
                if drawing.get("seqno") is not None
                else drawing_index,
                source_ref=f"page/{page_number}/drawing/{drawing_index}",
                confidence=1.0 if not unsupported else 0.5,
                fallback_mode=(
                    FallbackMode.ELEMENT if unsupported else FallbackMode.NONE
                ),
                shape_type=shape_type,
                path=items,
                fill_color=fill_color,
                fill_opacity=fill_opacity,
                stroke_color=stroke_color,
                stroke_opacity=stroke_opacity,
                stroke_width_pt=float(drawing.get("width") or 0.0),
                dash_style=(
                    str(drawing["dashes"]) if drawing.get("dashes") else None
                ),
            )
        )
    return elements


def extract_asset_elements(
    document: fitz.Document,
    page: fitz.Page,
    page_number: int,
) -> list[Element]:
    """Extract and z-order images and vector drawings from one page."""
    bbox_log = page.get_bboxlog()
    elements: list[Element] = [
        *extract_image_elements(document, page, page_number, bbox_log),
        *extract_shape_elements(page, page_number),
    ]
    return sorted(elements, key=lambda element: (element.z_order, element.id))
