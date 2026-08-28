"""Render intermediate pages as PPTX using Aspose.Slides FOSS."""

from __future__ import annotations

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
    ShapeElement,
    TableElement,
    TextElement,
    TextRun,
)
from .ooxml import apply_round_rect_adjustments, apply_shape_alpha, set_slide_size
from .text_normalize import normalize_list_marker_spacing


_FONT_FALLBACKS = {
    "DejaVuSansMono": "Courier New",
    "DejaVuSansMono-Bold": "Courier New",
    "STHeitiSC-Medium": "Microsoft YaHei",
    "SIL-Hei-Med-Jian": "Microsoft YaHei",
}

_CODE_FONT_FALLBACKS = {
    key.casefold(): value
    for key, value in _FONT_FALLBACKS.items()
    if key.startswith("DejaVuSansMono")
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


def _render_text(slide: Any, element: TextElement) -> list[Any]:
    shapes: list[Any] = []
    segment_index = 0
    for line in element.lines:
        for x, y, width, height, runs in _line_segments(line):
            name = element.id if segment_index == 0 else f"{element.id}-segment-{segment_index}"
            width *= 1.25
            shapes.append(
                _render_text_shape(
                    slide,
                    element,
                    name=name,
                    x=x,
                    y=y,
                    width=width,
                    height=height,
                    runs=runs,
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
) -> dict[str, dict[str, float]] | None:
    if isinstance(element, TextElement):
        shapes = _render_text(slide, element)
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
            spec = _render_element(presentation, slide, element)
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
                spec = _render_element(presentation, slide, element)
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
