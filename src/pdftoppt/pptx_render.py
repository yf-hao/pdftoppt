"""Render intermediate pages as PPTX using Aspose.Slides FOSS."""

from __future__ import annotations

import math
import statistics
from dataclasses import replace
from pathlib import Path
from typing import Any

import aspose.slides_foss as slides
from aspose.slides_foss.export import SaveFormat

from .model import (
    Color,
    DocumentModel,
    Element,
    ImageElement,
    PageModel,
    RasterElement,
    Rect,
    ShapeElement,
    TableElement,
    TextElement,
    TextRun,
)
from .ooxml import apply_round_rect_adjustments, apply_shape_alpha, set_slide_size
from .text_normalize import normalize_list_marker_spacing
from .text_symbols import (
    ARROW_CHARS,
    BIDI_HORIZONTAL_ARROW_CHARS,
    BIDI_VERTICAL_ARROW_CHARS,
    DOWN_ARROW_CHARS,
    LEFT_ARROW_CHARS,
    RIGHT_ARROW_CHARS,
    UP_ARROW_CHARS,
)


_FONT_FALLBACKS = {
    "DejaVuSansMono": "Courier New",
    "DejaVuSansMono-Bold": "Courier New",
    "STHeitiSC-Medium": "Microsoft YaHei",
}
_ORDINARY_LATIN_FONT = "Arial"
def _font_family(font_family: str) -> str:
    return _FONT_FALLBACKS.get(font_family, font_family)


def _is_title(element: TextElement) -> bool:
    return element.role == "title"


def _argb_color(fill_format: Any, color: Color, opacity: float) -> Any:
    current = fill_format.solid_fill_color.color
    color_type = type(current)
    alpha = round(max(0.0, min(1.0, opacity)) * 255)
    return color_type.from_argb(alpha, color.red, color.green, color.blue)


def _set_fill(fill_format: Any, color: Color | None, opacity: float) -> None:
    if color is None or opacity <= 0:
        fill_format.fill_type = slides.FillType.NO_FILL
        return
    fill_format.fill_type = slides.FillType.SOLID
    fill_format.solid_fill_color.color = _argb_color(fill_format, color, opacity)


def _set_line(shape: Any, color: Color | None, opacity: float, width_pt: float) -> None:
    _set_line_format(shape.line_format, color, opacity, width_pt)


def _set_line_format(
    line: Any,
    color: Color | None,
    opacity: float,
    width_pt: float,
) -> None:
    _set_fill(line.fill_format, color, opacity)
    if color is not None and opacity > 0:
        line.width = max(0.1, width_pt)


def _shape_box(element: Element) -> tuple[float, float, float, float]:
    return (
        element.bbox.x0,
        element.bbox.y0,
        max(0.01, element.bbox.width),
        max(0.01, element.bbox.height),
    )


def _disable_text_box_decoration(shape: Any) -> None:
    _set_fill(shape.fill_format, None, 0)
    _set_line(shape, None, 0, 0)


def _set_run_format(
    portion: Any,
    run: TextRun,
    element_opacity: float,
    *,
    title: bool,
    code: bool,
) -> None:
    fmt = portion.portion_format
    if run.font_family:
        font = slides.FontData(_font_family(run.font_family))
        if code:
            fmt.latin_font = font
            fmt.east_asian_font = font
        else:
            fmt.latin_font = slides.FontData(_ORDINARY_LATIN_FONT)
            fmt.east_asian_font = font
    elif not code:
        fmt.latin_font = slides.FontData(_ORDINARY_LATIN_FONT)
    if run.font_size_pt is not None:
        fmt.font_height = run.font_size_pt
    fmt.font_bold = title and run.bold
    fmt.font_italic = run.italic
    if run.color is not None:
        text_fill = fmt.fill_format
        _set_fill(text_fill, run.color, run.opacity * element_opacity)


def _is_arrow_run(run: TextRun) -> bool:
    return bool(run.text) and all(character in ARROW_CHARS for character in run.text)


def _arrow_is_horizontal(text: str) -> bool:
    return bool(
        any(character in RIGHT_ARROW_CHARS for character in text)
        or any(character in LEFT_ARROW_CHARS for character in text)
        or any(character in BIDI_HORIZONTAL_ARROW_CHARS for character in text)
    )


def _arrow_is_vertical(text: str) -> bool:
    return bool(
        any(character in UP_ARROW_CHARS for character in text)
        or any(character in DOWN_ARROW_CHARS for character in text)
        or any(character in BIDI_VERTICAL_ARROW_CHARS for character in text)
    )


def _arrow_group_bbox(
    run: TextRun,
    start: int,
    end: int,
) -> Rect | None:
    char_bboxes = run.char_bboxes
    if char_bboxes is not None and len(char_bboxes) == len(run.text):
        boxes = char_bboxes[start:end]
        if boxes:
            return Rect(
                x0=min(box.x0 for box in boxes),
                y0=min(box.y0 for box in boxes),
                x1=max(box.x1 for box in boxes),
                y1=max(box.y1 for box in boxes),
            )
    if run.bbox is None:
        return None
    scale = run.bbox.width / max(1, len(run.text))
    return Rect(
        x0=run.bbox.x0 + scale * start,
        y0=run.bbox.y0,
        x1=run.bbox.x0 + scale * end,
        y1=run.bbox.y1,
    )


def _visible_neighbor(
    runs: list[TextRun],
    index: int,
    step: int,
) -> TextRun | None:
    for candidate_index in range(index + step, len(runs) if step > 0 else -1, step):
        candidate = runs[candidate_index]
        if candidate.bbox is not None and candidate.text.strip() and not _is_arrow_run(
            candidate
        ):
            return candidate
    return None


def _arrow_gap_bbox(
    run: TextRun,
    context_runs: list[TextRun],
) -> Rect | None:
    """Use the gap between adjacent text runs for a compact pointer glyph."""
    if run.bbox is None or not _arrow_is_horizontal(run.text):
        return None
    run_index = next(
        (index for index, candidate in enumerate(context_runs) if candidate is run),
        None,
    )
    if run_index is None:
        return None
    previous = _visible_neighbor(context_runs, run_index, -1)
    following = _visible_neighbor(context_runs, run_index, 1)
    if previous is None or following is None:
        return None
    left = previous.bbox.x1 if previous.bbox is not None else run.bbox.x0
    right = following.bbox.x0 if following.bbox is not None else run.bbox.x1
    gap = right - left
    minimum_gap = max(run.bbox.width * 1.5, (run.font_size_pt or run.bbox.height) * 2.5)
    if gap <= minimum_gap:
        return None
    padding = min(
        gap * 0.25,
        max(2.0, (run.font_size_pt or run.bbox.height) * 0.65),
    )
    if gap <= padding * 2:
        return None
    return Rect(
        x0=left + padding,
        y0=run.bbox.y0,
        x1=right - padding,
        y1=run.bbox.y1,
    )


def _page_arrow_gap_bbox(
    run: TextRun,
    text_context: list[Element] | None,
) -> Rect | None:
    """Find text on either side when the arrow is its own PDF text block."""
    if run.bbox is None or not _arrow_is_horizontal(run.text) or not text_context:
        return None
    arrow_center_y = (run.bbox.y0 + run.bbox.y1) / 2
    candidates: list[TextRun] = []
    for element in text_context:
        if not isinstance(element, TextElement):
            continue
        for line in element.lines:
            for candidate in line.runs:
                if (
                    candidate is run
                    or candidate.bbox is None
                    or not candidate.text.strip()
                    or _is_arrow_run(candidate)
                ):
                    continue
                candidate_center_y = (candidate.bbox.y0 + candidate.bbox.y1) / 2
                if abs(candidate_center_y - arrow_center_y) <= max(
                    run.bbox.height * 0.5,
                    candidate.bbox.height * 0.75,
                ):
                    candidates.append(candidate)
    previous = [
        candidate
        for candidate in candidates
        if candidate.bbox is not None and candidate.bbox.x1 <= run.bbox.x0
    ]
    following = [
        candidate
        for candidate in candidates
        if candidate.bbox is not None and candidate.bbox.x0 >= run.bbox.x1
    ]
    if not previous or not following:
        return None
    left = max(candidate.bbox.x1 for candidate in previous if candidate.bbox is not None)
    right = min(candidate.bbox.x0 for candidate in following if candidate.bbox is not None)
    gap = right - left
    minimum_gap = max(run.bbox.width * 1.5, (run.font_size_pt or run.bbox.height) * 2.5)
    if gap <= minimum_gap:
        return None
    padding = min(
        gap * 0.25,
        max(2.0, (run.font_size_pt or run.bbox.height) * 0.65),
    )
    if gap <= padding * 2:
        return None
    return Rect(
        x0=left + padding,
        y0=run.bbox.y0,
        x1=right - padding,
        y1=run.bbox.y1,
    )


def _arrow_geometry(
    run: TextRun,
    context_runs: list[TextRun],
    text_context: list[Element] | None,
) -> Rect | None:
    return _arrow_gap_bbox(run, context_runs) or _page_arrow_gap_bbox(
        run,
        text_context,
    )


def _split_arrow_runs(run: TextRun) -> list[TextRun]:
    """Split directional glyphs while retaining their source character boxes."""
    if not any(character in ARROW_CHARS for character in run.text):
        return [run]
    groups: list[tuple[bool, int, int]] = []
    text_start = 0
    for index, character in enumerate(run.text):
        if character not in ARROW_CHARS:
            continue
        if text_start < index:
            groups.append((False, text_start, index))
        groups.append((True, index, index + 1))
        text_start = index + 1
    if text_start < len(run.text):
        groups.append((False, text_start, len(run.text)))
    result: list[TextRun] = []
    char_bboxes = run.char_bboxes
    has_char_bboxes = char_bboxes is not None and len(char_bboxes) == len(run.text)
    for _, start, end in groups:
        text = run.text[start:end]
        group_char_bboxes = (
            tuple(char_bboxes[start:end]) if has_char_bboxes else None
        )
        result.append(
            replace(
                run,
                text=text,
                bbox=_arrow_group_bbox(run, start, end),
                char_bboxes=group_char_bboxes,
            )
        )
    return result


def _render_arrow_shape(
    slide: Any,
    element: TextElement,
    run: TextRun,
    *,
    name: str,
    fallback: tuple[float, float, float, float],
    geometry: Rect | None = None,
) -> Any:
    bbox = geometry or run.bbox
    if bbox is None:
        x0, y0, width, height = fallback
        x1, y1 = x0 + width, y0 + height
    else:
        x0, y0, x1, y1 = (
            bbox.x0,
            bbox.y0,
            bbox.x1,
            bbox.y1,
        )
    width = max(0.01, x1 - x0)
    height = max(0.01, y1 - y0)
    font_size = run.font_size_pt or height
    center_x = (x0 + x1) / 2
    center_y = (y0 + y1) / 2
    is_right = any(character in RIGHT_ARROW_CHARS for character in run.text)
    is_left = any(character in LEFT_ARROW_CHARS for character in run.text)
    is_up = any(character in UP_ARROW_CHARS for character in run.text)
    is_down = any(character in DOWN_ARROW_CHARS for character in run.text)
    is_bidi = any(
        character in BIDI_HORIZONTAL_ARROW_CHARS for character in run.text
    )
    is_vertical_bidi = any(
        character in BIDI_VERTICAL_ARROW_CHARS for character in run.text
    )
    if is_up or is_down or is_vertical_bidi:
        shape = slide.shapes.add_connector(
            slides.ShapeType.LINE,
            center_x,
            y0,
            0.01,
            height,
        )
    else:
        shape = slide.shapes.add_connector(
            slides.ShapeType.LINE,
            x0,
            center_y,
            width,
            0.01,
        )
    shape.name = name
    shape.rotation = element.rotation
    color = run.color or Color(0, 0, 0)
    opacity = run.opacity * element.opacity * element.text_opacity
    _set_line(shape, color, opacity, max(0.75, min(4.0, font_size * 0.045)))
    line_format = shape.line_format
    line_format.begin_arrowhead_style = (
        slides.LineArrowheadStyle.TRIANGLE
        if is_left or is_bidi or is_up or is_vertical_bidi
        else slides.LineArrowheadStyle.NONE
    )
    line_format.end_arrowhead_style = (
        slides.LineArrowheadStyle.TRIANGLE
        if is_right or is_bidi or is_down or is_vertical_bidi
        else slides.LineArrowheadStyle.NONE
    )
    if (
        is_left
        or is_bidi
        or is_up
        or is_right
        or is_down
        or is_vertical_bidi
    ):
        line_format.begin_arrowhead_length = slides.LineArrowheadLength.LONG
        line_format.end_arrowhead_length = slides.LineArrowheadLength.LONG
        line_format.begin_arrowhead_width = slides.LineArrowheadWidth.MEDIUM
        line_format.end_arrowhead_width = slides.LineArrowheadWidth.MEDIUM
    return shape


def _normalize_list_marker_spacing(runs: list[TextRun]) -> list[TextRun]:
    """Keep a visible space after a list marker when PDF spans omit it."""
    return normalize_list_marker_spacing(runs)


def _line_segments(
    line: Any,
) -> list[tuple[float, float, float, float, list[TextRun]]]:
    runs = _normalize_list_marker_spacing(line.runs)
    if any(run.bbox is None for run in line.runs):
        return [(line.bbox.x0, line.bbox.y0, line.bbox.width, line.bbox.height, runs)]
    run_heights = [
        run.bbox.height for run in line.runs if run.bbox is not None
    ]
    typical_height = (
        min(run_heights) if len(run_heights) <= 2 else statistics.median(run_heights)
    )
    gap_threshold = max(2.0, typical_height * 0.5)
    outlier_height = typical_height * 2.5
    segments: list[list[TextRun]] = [[runs[0]]]
    for run in runs[1:]:
        previous = segments[-1][-1]
        assert previous.bbox is not None
        assert run.bbox is not None
        x_gap = run.bbox.x0 - previous.bbox.x1
        y_gap = abs(run.bbox.y0 - previous.bbox.y0)
        separate = (
            x_gap > gap_threshold
            or y_gap > typical_height * 1.5
            or previous.bbox.height > outlier_height
            or run.bbox.height > outlier_height
        )
        if separate:
            segments.append([run])
        else:
            segments[-1].append(run)
    result: list[tuple[float, float, float, float, list[TextRun]]] = []
    for segment in segments:
        visible_runs = segment
        x0 = min(run.bbox.x0 for run in segment if run.bbox is not None)
        for index, run in enumerate(segment):
            if run.bbox is None:
                continue
            stripped = run.text.lstrip(" ")
            if not stripped:
                continue
            if index == 0:
                leading = len(run.text) - len(stripped)
                char_width = (run.font_size_pt or line.bbox.height) * 0.6
                x0 = run.bbox.x0 + leading * char_width
                visible_runs = [
                    replace(run, text=stripped),
                    *segment[index + 1 :],
                ]
            elif all(not item.text.strip(" ") for item in segment[:index]):
                leading = len(run.text) - len(stripped)
                char_width = (run.font_size_pt or line.bbox.height) * 0.6
                x0 = run.bbox.x0 + leading * char_width
                visible_runs = [
                    replace(run, text=stripped),
                    *segment[index + 1 :],
                ]
            break
        x1 = max(run.bbox.x1 for run in segment if run.bbox is not None)
        y0 = min(run.bbox.y0 for run in segment if run.bbox is not None)
        y1 = max(run.bbox.y1 for run in segment if run.bbox is not None)
        result.append((x0, y0, x1 - x0, y1 - y0, visible_runs))
    return result


def _render_text_shape(
    slide: Any,
    element: TextElement,
    *,
    name: str,
    x: float,
    y: float,
    width: float,
    height: float,
    runs: list[TextRun],
) -> Any:
    shape = slide.shapes.add_auto_shape(
        slides.ShapeType.RECTANGLE,
        x,
        y,
        max(0.01, width),
        max(0.01, height),
    )
    shape.name = name
    shape.rotation = element.rotation
    _disable_text_box_decoration(shape)
    text_frame = shape.text_frame
    text_frame.text = ""
    text_format = text_frame.text_frame_format
    text_format.margin_left = 0
    text_format.margin_right = 0
    text_format.margin_top = 0
    text_format.margin_bottom = 0
    text_format.wrap_text = False
    text_format.autofit_type = slides.TextAutofitType.NONE
    paragraph = text_frame.paragraphs[0]
    if element.alignment:
        paragraph.paragraph_format.alignment = getattr(
            slides.TextAlignment,
            element.alignment.upper(),
            slides.TextAlignment.LEFT,
        )
    for run in runs:
        portion = slides.Portion(run.text)
        paragraph.portions.add(portion)
        _set_run_format(
            portion,
            run,
            element.opacity * element.text_opacity,
            title=_is_title(element),
            code=element.role == "code",
        )
    return shape


def _render_text(
    slide: Any,
    element: TextElement,
    text_context: list[Element] | None = None,
) -> list[Any]:
    shapes: list[Any] = []
    segment_index = 0
    for line in element.lines:
        prepared_line = replace(
            line,
            runs=[
                part
                for run in line.runs
                for part in _split_arrow_runs(run)
            ],
        )
        for x, y, width, height, runs in _line_segments(prepared_line):
            arrow_runs = [
                run
                for run in runs
                if _is_arrow_run(run)
                and (run.bbox is not None or len(runs) == 1)
            ]
            text_runs = [run for run in runs if run not in arrow_runs]
            if text_runs:
                text_boxes = [run.bbox for run in text_runs if run.bbox is not None]
                if text_boxes and len(text_boxes) == len(text_runs):
                    text_x = min(box.x0 for box in text_boxes)
                    text_y = min(box.y0 for box in text_boxes)
                    text_width = max(box.x1 for box in text_boxes) - text_x
                    text_height = max(box.y1 for box in text_boxes) - text_y
                else:
                    text_x, text_y, text_width, text_height = x, y, width, height
                name = (
                    element.id
                    if segment_index == 0
                    else f"{element.id}-segment-{segment_index}"
                )
                shapes.append(
                    _render_text_shape(
                        slide,
                        element,
                        name=name,
                        x=text_x,
                        y=text_y,
                        width=text_width * 1.25,
                        height=text_height,
                        runs=text_runs,
                    )
                )
                segment_index += 1
            for run in arrow_runs:
                name = (
                    element.id
                    if segment_index == 0
                    else f"{element.id}-segment-{segment_index}"
                )
                shapes.append(
                    _render_arrow_shape(
                        slide,
                        element,
                        run,
                        name=name,
                        fallback=(x, y, width, height),
                        geometry=_arrow_geometry(
                            run,
                            prepared_line.runs,
                            text_context,
                        ),
                    )
                )
                segment_index += 1
    return shapes


def _render_image(
    presentation: Any,
    slide: Any,
    element: ImageElement | RasterElement,
) -> Any:
    x, y, width, height = _shape_box(element)
    image = presentation.images.add_image(element.image_data)
    frame = slide.shapes.add_picture_frame(
        slides.ShapeType.RECTANGLE,
        x,
        y,
        width,
        height,
        image,
    )
    frame.name = element.id
    frame.rotation = element.rotation
    return frame


def _line_endpoints(element: ShapeElement) -> tuple[float, float, float, float] | None:
    """Return the first PDF line path endpoints instead of its stroke bbox."""
    for item in element.path:
        if item.get("op") != "l":
            continue
        start = item.get("start")
        end = item.get("end")
        if (
            isinstance(start, list)
            and len(start) == 2
            and isinstance(end, list)
            and len(end) == 2
        ):
            return (
                float(start[0]),
                float(start[1]),
                float(end[0]),
                float(end[1]),
            )
    return None


def _render_shape(slide: Any, element: ShapeElement) -> Any | None:
    if element.fallback_mode.value != "none":
        return None
    x, y, width, height = _shape_box(element)
    line_rotation = 0.0
    if element.shape_type == "rectangle":
        shape = slide.shapes.add_auto_shape(
            slides.ShapeType.RECTANGLE,
            x,
            y,
            width,
            height,
        )
    elif element.shape_type == "rounded_rectangle":
        shape = slide.shapes.add_auto_shape(
            slides.ShapeType.ROUND_CORNER_RECTANGLE,
            x,
            y,
            width,
            height,
        )
    elif element.shape_type == "line":
        endpoints = _line_endpoints(element)
        if endpoints is None:
            shape = slide.shapes.add_connector(
                slides.ShapeType.LINE,
                x,
                y,
                width,
                height,
            )
        else:
            start_x, start_y, end_x, end_y = endpoints
            delta_x = end_x - start_x
            delta_y = end_y - start_y
            if abs(delta_x) < 0.01 and abs(delta_y) < 0.01:
                return None
            if abs(delta_x) < 0.01:
                shape = slide.shapes.add_connector(
                    slides.ShapeType.LINE,
                    start_x,
                    min(start_y, end_y),
                    0.01,
                    max(0.01, abs(delta_y)),
                )
            elif abs(delta_y) < 0.01:
                shape = slide.shapes.add_connector(
                    slides.ShapeType.LINE,
                    min(start_x, end_x),
                    start_y,
                    max(0.01, abs(delta_x)),
                    0.01,
                )
            else:
                length = math.hypot(delta_x, delta_y)
                center_x = (start_x + end_x) / 2
                center_y = (start_y + end_y) / 2
                shape = slide.shapes.add_connector(
                    slides.ShapeType.LINE,
                    center_x - length / 2,
                    center_y - 0.005,
                    length,
                    0.01,
                )
                line_rotation = math.degrees(math.atan2(delta_y, delta_x))
    else:
        return None
    shape.name = element.id
    shape.rotation = element.rotation + line_rotation
    _set_fill(shape.fill_format, element.fill_color, element.fill_opacity)
    _set_line(
        shape,
        element.stroke_color,
        element.stroke_opacity,
        element.stroke_width_pt,
    )
    return shape


def _rounded_rect_adjustment(element: ShapeElement) -> int:
    """Convert the source corner radius to DrawingML's 0..50000 adjustment."""
    radii: list[float] = []
    for item in element.path:
        if item.get("op") != "c":
            continue
        points = item.get("points")
        if not isinstance(points, list) or len(points) < 4:
            continue
        start, end = points[0], points[-1]
        if not (
            isinstance(start, list)
            and isinstance(end, list)
            and len(start) == 2
            and len(end) == 2
        ):
            continue
        radius = min(abs(float(start[0]) - float(end[0])), abs(float(start[1]) - float(end[1])))
        if radius > 0:
            radii.append(radius)
    radius = min(radii, default=min(element.bbox.width, element.bbox.height) / 10)
    minimum_dimension = min(element.bbox.width, element.bbox.height)
    if minimum_dimension <= 0:
        return 1
    return round(radius / minimum_dimension * 100_000)


def _table_boundaries(element: TableElement) -> tuple[list[float], list[float]]:
    if element.borders:
        first = element.borders[0]
        row_lines = [float(value) for value in first.get("row_lines", [])]
        column_lines = [float(value) for value in first.get("column_lines", [])]
        if len(row_lines) == element.rows + 1 and len(column_lines) == element.columns + 1:
            return row_lines, column_lines
    cell_boxes = [
        cell.get("bbox")
        for cell in element.cells
        if isinstance(cell.get("bbox"), dict)
    ]
    row_lines = sorted(
        {
            float(value)
            for bbox in cell_boxes
            for value in (bbox.get("y0"), bbox.get("y1"))
        }
    )
    column_lines = sorted(
        {
            float(value)
            for bbox in cell_boxes
            for value in (bbox.get("x0"), bbox.get("x1"))
        }
    )
    if len(row_lines) != element.rows + 1 or len(column_lines) != element.columns + 1:
        row_lines = [
            element.bbox.y0 + element.bbox.height * index / element.rows
            for index in range(element.rows + 1)
        ]
        column_lines = [
            element.bbox.x0 + element.bbox.width * index / element.columns
            for index in range(element.columns + 1)
        ]
    return row_lines, column_lines


def _render_table(slide: Any, element: TableElement) -> Any | None:
    if element.fallback_mode.value != "none":
        return None
    row_lines, column_lines = _table_boundaries(element)
    column_widths = [
        max(0.01, column_lines[index + 1] - column_lines[index])
        for index in range(element.columns)
    ]
    row_heights = [
        max(0.01, row_lines[index + 1] - row_lines[index])
        for index in range(element.rows)
    ]
    table = slide.shapes.add_table(
        element.bbox.x0,
        element.bbox.y0,
        column_widths,
        row_heights,
    )
    table.name = element.id
    table.rotation = element.rotation
    cells = {
        (int(cell["row"]), int(cell["column"])): cell
        for cell in element.cells
    }
    for row_index in range(element.rows):
        for column_index in range(element.columns):
            cell = table.rows[row_index].as_i_cell_collection[column_index]
            cell.cell_format.fill_format.fill_type = slides.FillType.SOLID
            fill_color = Color(245, 246, 248) if row_index == 0 else Color(255, 255, 255)
            _set_fill(cell.cell_format.fill_format, fill_color, 1.0)
            for border in (
                cell.cell_format.border_top,
                cell.cell_format.border_bottom,
                cell.cell_format.border_left,
                cell.cell_format.border_right,
            ):
                _set_line_format(border, Color(210, 213, 218), 1.0, 0.75)
            cell.margin_left = 7
            cell.margin_right = 7
            cell.margin_top = 3
            cell.margin_bottom = 3
            text = str(cells.get((row_index, column_index), {}).get("text", ""))
            cell.text_frame.text = text
            cell.text_frame.text_frame_format.wrap_text = True
            if text:
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.paragraph_format.alignment = (
                    slides.TextAlignment.CENTER
                    if row_index == 0
                    else slides.TextAlignment.LEFT
                )
                portion = paragraph.portions[0]
                portion.portion_format.font_height = 12
                portion.portion_format.font_bold = False
                font = slides.FontData(
                    "Microsoft YaHei" if row_index == 0 else "Courier New"
                )
                portion.portion_format.latin_font = font
                portion.portion_format.east_asian_font = font
                _set_fill(
                    portion.portion_format.fill_format,
                    Color(0, 0, 0),
                    1.0,
                )
    return table


def _text_alpha(element: TextElement) -> float | None:
    opacities = {
        run.opacity * element.opacity * element.text_opacity
        for line in element.lines
        for run in line.runs
    }
    if len(opacities) == 1:
        return opacities.pop()
    return None


def _shape_alpha(element: ShapeElement) -> dict[str, float]:
    result: dict[str, float] = {}
    if element.fill_color is not None:
        result["fill"] = element.opacity * element.fill_opacity
    if element.stroke_color is not None:
        result["stroke"] = element.opacity * element.stroke_opacity
    return result


def _render_element(
    presentation: Any,
    slide: Any,
    element: Element,
    text_context: list[Element] | None = None,
) -> dict[str, dict[str, float]] | None:
    if isinstance(element, TextElement):
        shapes = _render_text(slide, element, text_context)
        alpha = _text_alpha(element)
        if alpha is None:
            return None
        return {shape.name: {"text": alpha} for shape in shapes}
    if isinstance(element, (ImageElement, RasterElement)):
        _render_image(presentation, slide, element)
        return None
    if isinstance(element, ShapeElement):
        shape = _render_shape(slide, element)
        return {shape.name: _shape_alpha(element)} if shape is not None else None
    if isinstance(element, TableElement):
        _render_table(slide, element)
        return None
    return None


def _render_items(element: Element) -> list[Element]:
    if not isinstance(element, TextElement):
        return [element]
    line_orders = [line.z_order for line in element.lines]
    if (
        len(set(line_orders)) <= 1
        or any(order is None for order in line_orders)
    ):
        return [element]
    return [
        replace(
            element,
            id=f"{element.id}-line-{line_index}",
            z_order=line.z_order if line.z_order is not None else element.z_order,
            lines=[line],
        )
        for line_index, line in enumerate(element.lines)
    ]


def render_page(
    page: PageModel,
    output: Path,
) -> Path:
    """Render one intermediate page to a PPTX file."""
    output = output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    with slides.Presentation() as presentation:
        slide = presentation.slides[0]
        alpha_specs: dict[str, dict[str, float]] = {}
        rounded_adjustments: dict[str, int] = {}
        items = [
            item
            for element in page.elements
            for item in _render_items(element)
        ]
        for element in sorted(items, key=lambda item: (item.z_order, item.id)):
            spec = _render_element(presentation, slide, element, items)
            if spec:
                alpha_specs.update(spec)
            if (
                isinstance(element, ShapeElement)
                and element.shape_type == "rounded_rectangle"
            ):
                rounded_adjustments[element.id] = _rounded_rect_adjustment(element)
        presentation.save(str(output), SaveFormat.PPTX)
    apply_shape_alpha(output, alpha_specs)
    apply_round_rect_adjustments(output, rounded_adjustments)
    set_slide_size(output, page.width_pt, page.height_pt)
    return output


def render_document(document: DocumentModel, output: Path) -> Path:
    """Render all pages of a document model to one PPTX."""
    if not document.pages:
        raise ValueError("document must contain at least one page")
    dimensions = {
        (round(page.width_pt, 3), round(page.height_pt, 3))
        for page in document.pages
    }
    if len(dimensions) != 1:
        raise ValueError("all pages must have the same dimensions for one PPTX")
    output = output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    with slides.Presentation() as presentation:
        first_slide = presentation.slides[0]
        alpha_specs: dict[str, dict[str, float]] = {}
        rounded_adjustments: dict[str, int] = {}
        for page_index, page in enumerate(document.pages):
            slide = (
                first_slide
                if page_index == 0
                else presentation.slides.add_empty_slide(presentation.layout_slides[0])
            )
            items = [
                item
                for element in page.elements
                for item in _render_items(element)
            ]
            for element in sorted(items, key=lambda item: (item.z_order, item.id)):
                spec = _render_element(presentation, slide, element, items)
                if spec:
                    alpha_specs.update(spec)
                if (
                    isinstance(element, ShapeElement)
                    and element.shape_type == "rounded_rectangle"
                ):
                    rounded_adjustments[element.id] = _rounded_rect_adjustment(element)
        presentation.save(str(output), SaveFormat.PPTX)
    apply_shape_alpha(output, alpha_specs)
    apply_round_rect_adjustments(output, rounded_adjustments)
    width_pt, height_pt = next(iter(dimensions))
    set_slide_size(output, width_pt, height_pt)
    return output
