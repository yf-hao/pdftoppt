"""Render intermediate pages as PPTX using Aspose.Slides FOSS."""

from __future__ import annotations

import statistics
from dataclasses import dataclass, replace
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
from .ooxml import (
    apply_round_rect_adjustments,
    apply_shape_alpha,
    normalize_font_typefaces,
    set_slide_size,
)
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


_LONG_ARROW_FONT_MULTIPLIER = 3.0
_LONG_ARROW_GLYPH_MULTIPLIER = 3.0


@dataclass(frozen=True)
class _ArrowGeometry:
    render_bbox: Rect
    raw_length: float


_FONT_FALLBACKS = {
    "DejaVuSansMono": "Courier New",
    "DejaVuSansMono-Bold": "Courier New",
    "DejaVuSansMono-Oblique": "Courier New",
    "STHeitiSC-Medium": "Microsoft YaHei",
    "SIL-Hei-Med-Jian": "Microsoft YaHei",
    "NewCMMath-Book": "Cambria Math",
}

_CODE_FONT_FALLBACKS = {
    key.casefold(): value
    for key, value in _FONT_FALLBACKS.items()
    if key.casefold().startswith("dejavusansmono")
}


def _font_family(font_family: str, *, include_cjk: bool = True) -> str:
    name = font_family.strip()
    if not include_cjk:
        return _CODE_FONT_FALLBACKS.get(name.casefold(), name)
    return next(
        (
            replacement
            for source, replacement in _FONT_FALLBACKS.items()
            if source.casefold() == name.casefold()
        ),
        name,
    )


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
    if code:
        font_name = (
            _font_family(run.font_family, include_cjk=False)
            if run.font_family
            else "Courier New"
        )
        font = slides.FontData(font_name)
        fmt.latin_font = font
        fmt.east_asian_font = font
    else:
        east_asian_name = (
            _font_family(run.font_family)
            if run.font_family
            else "Microsoft YaHei"
        )
        fmt.latin_font = slides.FontData("Arial")
        fmt.east_asian_font = slides.FontData(east_asian_name)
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


def _same_horizontal_baseline(left: TextRun, right: TextRun) -> bool:
    if left.bbox is None or right.bbox is None:
        return False
    left_center = (left.bbox.y0 + left.bbox.y1) / 2
    right_center = (right.bbox.y0 + right.bbox.y1) / 2
    return abs(left_center - right_center) <= max(
        left.bbox.height * 0.5,
        right.bbox.height * 0.75,
    )


def _same_vertical_axis(left: TextRun, right: TextRun) -> bool:
    if left.bbox is None or right.bbox is None:
        return False
    left_center = (left.bbox.x0 + left.bbox.x1) / 2
    right_center = (right.bbox.x0 + right.bbox.x1) / 2
    return abs(left_center - right_center) <= max(
        left.bbox.width * 0.5,
        right.bbox.width * 0.75,
    )


def _is_inline_arrow(
    run: TextRun,
    context_runs: list[TextRun],
) -> bool:
    """Identify arrows surrounded by normal text spacing on the same line."""
    if run.bbox is None or not any(character in ARROW_CHARS for character in run.text):
        return False
    run_index = next(
        (index for index, candidate in enumerate(context_runs) if candidate is run),
        None,
    )
    if run_index is None:
        return False
    previous = _visible_neighbor(context_runs, run_index, -1)
    following = _visible_neighbor(context_runs, run_index, 1)
    if (
        previous is None
        or following is None
        or not _same_horizontal_baseline(run, previous)
        or not _same_horizontal_baseline(run, following)
    ):
        return False
    font_size = run.font_size_pt or run.bbox.height
    maximum_inline_gap = font_size * 1.5
    previous_gap = run.bbox.x0 - previous.bbox.x1
    following_gap = following.bbox.x0 - run.bbox.x1
    return previous_gap <= maximum_inline_gap and following_gap <= maximum_inline_gap


def _arrow_gap_bbox(
    run: TextRun,
    context_runs: list[TextRun],
) -> _ArrowGeometry | None:
    """Find a long connector gap between neighboring runs on one text line."""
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
    if (
        previous is None
        or following is None
        or not _same_horizontal_baseline(run, previous)
        or not _same_horizontal_baseline(run, following)
    ):
        return None
    left = previous.bbox.x1
    right = following.bbox.x0
    gap = right - left
    minimum_gap = max(
        run.bbox.width * 1.5,
        (run.font_size_pt or run.bbox.height) * 2.5,
    )
    if gap <= minimum_gap:
        return None
    padding = min(
        gap * 0.25,
        max(2.0, (run.font_size_pt or run.bbox.height) * 0.65),
    )
    if gap <= padding * 2:
        return None
    return _ArrowGeometry(
        render_bbox=Rect(
            x0=left + padding,
            y0=run.bbox.y0,
            x1=right - padding,
            y1=run.bbox.y1,
        ),
        raw_length=gap,
    )


def _page_arrow_gap_bbox(
    run: TextRun,
    text_context: list[Element] | None,
) -> _ArrowGeometry | None:
    """Find aligned text on either side of a standalone arrow run."""
    if run.bbox is None or not text_context:
        return None
    horizontal = _arrow_is_horizontal(run.text)
    vertical = _arrow_is_vertical(run.text)
    if not horizontal and not vertical:
        return None
    candidates: list[TextRun] = []
    for element in text_context:
        if not isinstance(element, TextElement):
            continue
        for line in element.lines:
            for source_run in line.runs:
                for candidate in _split_arrow_runs(source_run):
                    if (
                        candidate is run
                        or candidate.bbox is None
                        or not candidate.text.strip()
                        or _is_arrow_run(candidate)
                    ):
                        continue
                    aligned = (
                        _same_horizontal_baseline(run, candidate)
                        if horizontal
                        else _same_vertical_axis(run, candidate)
                    )
                    if aligned:
                        candidates.append(candidate)
    if horizontal:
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
        left = max(
            candidate.bbox.x1
            for candidate in previous
            if candidate.bbox is not None
        )
        right = min(
            candidate.bbox.x0
            for candidate in following
            if candidate.bbox is not None
        )
        gap = right - left
        minimum_gap = max(
            run.bbox.width * 1.5,
            (run.font_size_pt or run.bbox.height) * 2.5,
        )
        if gap <= minimum_gap:
            return None
        padding = min(
            gap * 0.25,
            max(2.0, (run.font_size_pt or run.bbox.height) * 0.65),
        )
        if gap <= padding * 2:
            return None
        return _ArrowGeometry(
            render_bbox=Rect(
                x0=left + padding,
                y0=run.bbox.y0,
                x1=right - padding,
                y1=run.bbox.y1,
            ),
            raw_length=gap,
        )
    previous = [
        candidate
        for candidate in candidates
        if candidate.bbox is not None and candidate.bbox.y1 <= run.bbox.y0
    ]
    following = [
        candidate
        for candidate in candidates
        if candidate.bbox is not None and candidate.bbox.y0 >= run.bbox.y1
    ]
    if not previous or not following:
        return None
    top = max(
        candidate.bbox.y1
        for candidate in previous
        if candidate.bbox is not None
    )
    bottom = min(
        candidate.bbox.y0
        for candidate in following
        if candidate.bbox is not None
    )
    gap = bottom - top
    minimum_gap = max(
        run.bbox.height * 1.5,
        (run.font_size_pt or run.bbox.width) * 2.5,
    )
    if gap <= minimum_gap:
        return None
    padding = min(
        gap * 0.25,
        max(2.0, (run.font_size_pt or run.bbox.width) * 0.65),
    )
    if gap <= padding * 2:
        return None
    return _ArrowGeometry(
        render_bbox=Rect(
            x0=run.bbox.x0,
            y0=top + padding,
            x1=run.bbox.x1,
            y1=bottom - padding,
        ),
        raw_length=gap,
    )


def _arrow_geometry(
    run: TextRun,
    context_runs: list[TextRun],
    text_context: list[Element] | None,
) -> _ArrowGeometry | None:
    return _arrow_gap_bbox(run, context_runs) or _page_arrow_gap_bbox(
        run,
        text_context,
    )


def _arrow_glyph_extent(run: TextRun) -> float:
    if run.bbox is None:
        return 0.0
    if run.char_bboxes is not None and len(run.char_bboxes) == len(run.text):
        if _arrow_is_horizontal(run.text):
            return max(box.width for box in run.char_bboxes)
        return max(box.height for box in run.char_bboxes)
    return run.bbox.width if _arrow_is_horizontal(run.text) else run.bbox.height


def _is_long_arrow(
    run: TextRun,
    geometry: _ArrowGeometry | None,
) -> bool:
    """Require a clearly extended connector before replacing the glyph."""
    if run.bbox is None or geometry is None:
        return False
    font_size = run.font_size_pt or run.bbox.height
    required_length = max(
        font_size * _LONG_ARROW_FONT_MULTIPLIER,
        _arrow_glyph_extent(run) * _LONG_ARROW_GLYPH_MULTIPLIER,
    )
    return geometry.raw_length >= required_length


def _split_arrow_runs(run: TextRun) -> list[TextRun]:
    """Split directional glyphs while retaining their source character boxes."""
    if not any(character in ARROW_CHARS for character in run.text):
        return [run]
    groups: list[tuple[int, int]] = []
    text_start = 0
    for index, character in enumerate(run.text):
        if character not in ARROW_CHARS:
            continue
        if text_start < index:
            groups.append((text_start, index))
        groups.append((index, index + 1))
        text_start = index + 1
    if text_start < len(run.text):
        groups.append((text_start, len(run.text)))
    result: list[TextRun] = []
    char_bboxes = run.char_bboxes
    has_char_bboxes = char_bboxes is not None and len(char_bboxes) == len(run.text)
    for start, end in groups:
        group_char_bboxes = (
            tuple(char_bboxes[start:end]) if has_char_bboxes else None
        )
        result.append(
            replace(
                run,
                text=run.text[start:end],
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
    geometry: _ArrowGeometry,
) -> Any:
    x0, y0, x1, y1 = (
        geometry.render_bbox.x0,
        geometry.render_bbox.y0,
        geometry.render_bbox.x1,
        geometry.render_bbox.y1,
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
        split_runs = [
            (run, _split_arrow_runs(run))
            for run in line.runs
        ]
        expanded_runs = [
            part
            for _, parts in split_runs
            for part in parts
        ]
        arrow_geometries: dict[int, _ArrowGeometry] = {}
        if element.role != "code":
            for run in expanded_runs:
                if not _is_arrow_run(run):
                    continue
                if _is_inline_arrow(run, expanded_runs):
                    continue
                geometry = _arrow_geometry(run, expanded_runs, text_context)
                if _is_long_arrow(run, geometry):
                    assert geometry is not None
                    arrow_geometries[id(run)] = geometry
        prepared_runs: list[TextRun] = []
        for original_run, parts in split_runs:
            selected_parts = [
                part for part in parts if id(part) in arrow_geometries
            ]
            if selected_parts:
                prepared_runs.extend(parts)
            else:
                prepared_runs.append(original_run)
        prepared_line = replace(line, runs=prepared_runs)
        for x, y, width, height, runs in _line_segments(prepared_line):
            arrow_runs: list[tuple[TextRun, Rect]] = []
            text_runs: list[TextRun] = []
            for run in runs:
                geometry = arrow_geometries.get(id(run))
                if geometry is not None:
                    arrow_runs.append((run, geometry))
                    continue
                text_runs.append(run)
            if text_runs:
                text_boxes = [
                    run.bbox for run in text_runs if run.bbox is not None
                ]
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
            for run, geometry in arrow_runs:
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
                        geometry=geometry,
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


def _render_shape(slide: Any, element: ShapeElement) -> Any | None:
    if element.fallback_mode.value != "none":
        return None
    x, y, width, height = _shape_box(element)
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
        shape = slide.shapes.add_connector(
            slides.ShapeType.LINE,
            x,
            y,
            width,
            height,
        )
    else:
        return None
    shape.name = element.id
    shape.rotation = element.rotation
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
    normalize_font_typefaces(output)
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
    normalize_font_typefaces(output)
    return output
