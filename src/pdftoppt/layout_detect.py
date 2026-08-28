"""Detect reusable courseware layout patterns from the intermediate model."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from io import BytesIO

from PIL import Image

from .model import ImageElement, PageModel, Rect, ShapeElement, TextElement


@dataclass(frozen=True)
class TableCandidate:
    bbox: Rect
    rows: int
    columns: int
    row_lines: tuple[float, ...]
    column_lines: tuple[float, ...]
    source_image_id: str | None
    confidence: float
    reason: str


@dataclass(frozen=True)
class RasterImageClassification:
    """Classify whether a raster image is safe to consider as a table."""

    classification: str
    confidence: float
    reason: str
    area_ratio: float
    horizontal_lines: int
    vertical_lines: int
    grid_regularity: float


@dataclass(frozen=True)
class PromptBoxCandidate:
    bbox: Rect
    background_id: str
    text_ids: tuple[str, ...]
    confidence: float


@dataclass(frozen=True)
class ArrowCandidate:
    source_id: str
    bbox: Rect
    kind: str
    confidence: float


def _line_groups(indices: list[int]) -> list[tuple[int, int]]:
    if not indices:
        return []
    groups: list[tuple[int, int]] = []
    start = previous = indices[0]
    for index in indices[1:]:
        if index > previous + 1:
            groups.append((start, previous))
            start = index
        previous = index
    groups.append((start, previous))
    return groups


def _grid_lines(image_data: bytes) -> tuple[list[int], list[int]]:
    with Image.open(BytesIO(image_data)) as image:
        rgba = image.convert("RGBA")
        width, height = rgba.size
        horizontal: list[int] = []
        vertical: list[int] = []
        for y in range(height):
            dark = sum(
                1
                for x in range(width)
                if rgba.getpixel((x, y))[3] > 0
                and min(rgba.getpixel((x, y))[:3]) < 245
            )
            if dark / width >= 0.75:
                horizontal.append(y)
        for x in range(width):
            dark = sum(
                1
                for y in range(height)
                if rgba.getpixel((x, y))[3] > 0
                and min(rgba.getpixel((x, y))[:3]) < 245
            )
            if dark / height >= 0.75:
                vertical.append(x)
        return (
            [round((start + end) / 2) for start, end in _line_groups(horizontal)],
            [round((start + end) / 2) for start, end in _line_groups(vertical)],
        )


def _line_spacing_regularity(lines: list[int]) -> float:
    if len(lines) < 3:
        return 0.0
    gaps = [right - left for left, right in zip(lines, lines[1:])]
    mean_gap = sum(gaps) / len(gaps)
    if mean_gap <= 0:
        return 0.0
    mean_deviation = sum(abs(gap - mean_gap) for gap in gaps) / len(gaps)
    return max(0.0, min(1.0, 1.0 - mean_deviation / mean_gap))


def classify_raster_image(
    image: ImageElement,
    page: PageModel,
) -> RasterImageClassification:
    """Classify an image before any OCR or native-table replacement."""
    if not image.image_data:
        return RasterImageClassification(
            classification="ambiguous_image",
            confidence=0.0,
            reason="image_data_unavailable",
            area_ratio=0.0,
            horizontal_lines=0,
            vertical_lines=0,
            grid_regularity=0.0,
        )
    page_area = page.width_pt * page.height_pt
    area_ratio = (
        image.bbox.width * image.bbox.height / page_area
        if page_area > 0
        else 0.0
    )
    if area_ratio >= 0.5:
        return RasterImageClassification(
            classification="page_content_image",
            confidence=0.99,
            reason="dominant_page_image",
            area_ratio=area_ratio,
            horizontal_lines=0,
            vertical_lines=0,
            grid_regularity=0.0,
        )
    horizontal, vertical = _grid_lines(image.image_data)
    grid_regularity = (
        _line_spacing_regularity(horizontal) + _line_spacing_regularity(vertical)
    ) / 2
    if len(horizontal) < 3 or len(vertical) < 3:
        return RasterImageClassification(
            classification="non_table_image",
            confidence=0.95,
            reason="insufficient_grid_lines",
            area_ratio=area_ratio,
            horizontal_lines=len(horizontal),
            vertical_lines=len(vertical),
            grid_regularity=grid_regularity,
        )
    if grid_regularity < 0.72:
        return RasterImageClassification(
            classification="ambiguous_image",
            confidence=1.0 - grid_regularity,
            reason="irregular_grid_geometry",
            area_ratio=area_ratio,
            horizontal_lines=len(horizontal),
            vertical_lines=len(vertical),
            grid_regularity=grid_regularity,
        )
    return RasterImageClassification(
        classification="raster_table",
        confidence=min(1.0, 0.75 + 0.25 * grid_regularity),
        reason="regular_raster_table_grid",
        area_ratio=area_ratio,
        horizontal_lines=len(horizontal),
        vertical_lines=len(vertical),
        grid_regularity=grid_regularity,
    )


def _image_table_candidate(
    image: ImageElement,
    classification: RasterImageClassification,
) -> TableCandidate | None:
    if not image.image_data:
        return None
    if classification.classification != "raster_table":
        return None
    horizontal, vertical = _grid_lines(image.image_data)
    if len(horizontal) < 3 or len(vertical) < 3:
        return None
    with Image.open(BytesIO(image.image_data)) as source:
        width, height = source.size
    row_lines = tuple(
        image.bbox.y0 + line / height * image.bbox.height for line in horizontal
    )
    column_lines = tuple(
        image.bbox.x0 + line / width * image.bbox.width for line in vertical
    )
    rows = len(row_lines) - 1
    columns = len(column_lines) - 1
    if rows < 2 or columns < 2:
        return None
    return TableCandidate(
        bbox=image.bbox,
        rows=rows,
        columns=columns,
        row_lines=row_lines,
        column_lines=column_lines,
        source_image_id=image.id,
        confidence=min(1.0, 0.7 + 0.05 * min(rows * columns, 6)),
        reason="raster_table_requires_text_recovery",
    )


def detect_table_candidates(
    page: PageModel,
    classifications: Mapping[str, RasterImageClassification] | None = None,
) -> list[TableCandidate]:
    """Detect table-like raster images without inventing cell text."""
    return [
        candidate
        for element in page.elements
        if isinstance(element, ImageElement)
        and (
            candidate := _image_table_candidate(
                element,
                (
                    classifications[element.id]
                    if classifications is not None and element.id in classifications
                    else classify_raster_image(element, page)
                ),
            )
        )
        is not None
    ]


def detect_prompt_boxes(page: PageModel) -> list[PromptBoxCandidate]:
    """Find large rectangle backgrounds containing text elements."""
    candidates: list[PromptBoxCandidate] = []
    for background in (
        element
        for element in page.elements
        if isinstance(element, ShapeElement) and element.shape_type == "rectangle"
    ):
        text_ids = tuple(
            element.id
            for element in page.elements
            if isinstance(element, TextElement)
            and _intersects(background.bbox, element.bbox)
        )
        if not text_ids:
            continue
        candidates.append(
            PromptBoxCandidate(
                bbox=background.bbox,
                background_id=background.id,
                text_ids=text_ids,
                confidence=0.8 if len(text_ids) >= 1 else 0.5,
            )
        )
    return candidates


def detect_arrows(page: PageModel) -> list[ArrowCandidate]:
    """Detect explicit arrow glyphs and line candidates for later styling."""
    candidates: list[ArrowCandidate] = []
    for element in page.elements:
        if isinstance(element, TextElement):
            text = "".join(
                run.text for line in element.lines for run in line.runs
            )
            if any(symbol in text for symbol in ("←", "→", "↑", "↓")):
                candidates.append(
                    ArrowCandidate(
                        source_id=element.id,
                        bbox=element.bbox,
                        kind="glyph",
                        confidence=1.0,
                    )
                )
        elif isinstance(element, ShapeElement):
            if element.shape_type == "line":
                candidates.append(
                    ArrowCandidate(
                        source_id=element.id,
                        bbox=element.bbox,
                        kind="line",
                        confidence=0.6,
                    )
                )
    return candidates


def _intersects(left: Rect, right: Rect) -> bool:
    return not (
        left.x1 <= right.x0
        or right.x1 <= left.x0
        or left.y1 <= right.y0
        or right.y1 <= left.y0
    )
