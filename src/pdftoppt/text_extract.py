"""Extract text blocks into the intermediate document model."""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterable
from typing import Any

import fitz

from .model import Color, Rect, TextElement, TextLine, TextRun
from .text_normalize import normalize_list_marker_spacing
from .text_symbols import ARROW_CHARS


_BOLD_FLAG = 16
_ITALIC_FLAG = 2
_MONOSPACED_FLAG = 8


def _span_color(value: Any) -> Color | None:
    if value is None:
        return None
    color = int(value)
    return Color(
        red=(color >> 16) & 0xFF,
        green=(color >> 8) & 0xFF,
        blue=color & 0xFF,
    )


def _span_bbox(span: dict[str, Any]) -> Rect | None:
    bbox = span.get("bbox")
    if not bbox or len(bbox) != 4:
        return None
    return Rect(*[float(value) for value in bbox])


def _trace_char_bboxes(
    span: dict[str, Any],
    text_trace: Iterable[dict[str, Any]] | None,
) -> tuple[Rect, ...] | None:
    """Return character-level geometry when a PDF trace matches the span."""
    if text_trace is None:
        return None
    span_text = str(span.get("text", ""))
    span_bbox = _span_bbox(span)
    if not span_text or span_bbox is None:
        return None
    best_chars: list[Any] | None = None
    best_score = -1.0
    span_area = max(0.01, span_bbox.width * span_bbox.height)
    for trace in text_trace:
        chars = trace.get("chars", [])
        trace_text = "".join(
            chr(int(character[0]))
            for character in chars
            if character
        )
        if trace_text != span_text:
            continue
        trace_bbox = trace.get("bbox")
        if not trace_bbox or len(trace_bbox) != 4:
            continue
        trace_rect = Rect(*[float(value) for value in trace_bbox])
        overlap_width = min(span_bbox.x1, trace_rect.x1) - max(
            span_bbox.x0, trace_rect.x0
        )
        overlap_height = min(span_bbox.y1, trace_rect.y1) - max(
            span_bbox.y0, trace_rect.y0
        )
        if overlap_width <= 0 or overlap_height <= 0:
            continue
        overlap = overlap_width * overlap_height
        trace_area = max(0.01, trace_rect.width * trace_rect.height)
        span_ratio = overlap / span_area
        trace_ratio = overlap / trace_area
        if span_ratio < 0.5 or trace_ratio < 0.5:
            continue
        score = span_ratio + trace_ratio
        if score > best_score:
            best_score = score
            best_chars = list(chars)
    if best_chars is None or len(best_chars) != len(span_text):
        return None
    boxes: list[Rect] = []
    for character in best_chars:
        bbox = character[3] if len(character) > 3 else None
        if not bbox or len(bbox) != 4:
            return None
        boxes.append(Rect(*[float(value) for value in bbox]))
    return tuple(boxes)


def _block_bbox(block: dict[str, Any]) -> Rect:
    bbox = block.get("bbox")
    if not bbox or len(bbox) != 4:
        raise ValueError("text block does not contain a valid bbox")
    return Rect(*[float(value) for value in bbox])


def _text_z_order(
    block_bbox: Rect,
    bbox_log: Iterable[tuple[Any, ...]] | None,
    fallback: int,
    *,
    text_spans: Iterable[dict[str, Any]],
    text_trace: Iterable[dict[str, Any]] | None,
) -> int:
    if text_trace is not None:
        matching_trace = []
        for span in text_spans:
            span_bbox = _span_bbox(span)
            normalized_span_text = "".join(str(span.get("text", "")).split())
            if span_bbox is None or not normalized_span_text:
                continue
            exact_matches: list[tuple[float, int]] = []
            partial_matches: list[tuple[float, int]] = []
            for trace in text_trace:
                trace_text = "".join(
                    chr(int(character[0]))
                    for character in trace.get("chars", [])
                    if character
                )
                normalized_trace_text = "".join(trace_text.split())
                bbox = trace.get("bbox")
                if not normalized_trace_text or not bbox or len(bbox) != 4:
                    continue
                exact_match = normalized_span_text == normalized_trace_text
                partial_match = (
                    len(normalized_span_text) >= 2
                    and len(normalized_trace_text) >= 2
                    and (
                        normalized_span_text in normalized_trace_text
                        or normalized_trace_text in normalized_span_text
                    )
                )
                if not exact_match and not partial_match:
                    continue
                trace_bbox = Rect(*[float(value) for value in bbox])
                overlap_width = min(span_bbox.x1, trace_bbox.x1) - max(
                    span_bbox.x0, trace_bbox.x0
                )
                overlap_height = min(span_bbox.y1, trace_bbox.y1) - max(
                    span_bbox.y0, trace_bbox.y0
                )
                if overlap_width <= 0 or overlap_height <= 0:
                    continue
                overlap = overlap_width * overlap_height
                span_area = max(0.01, span_bbox.width * span_bbox.height)
                trace_area = max(0.01, trace_bbox.width * trace_bbox.height)
                span_ratio = overlap / span_area
                trace_ratio = overlap / trace_area
                minimum_ratio = 0.5 if exact_match else 0.8
                if span_ratio < minimum_ratio or trace_ratio < minimum_ratio:
                    continue
                score = span_ratio + trace_ratio
                candidate = (score, int(trace.get("seqno", fallback)))
                if exact_match:
                    exact_matches.append(candidate)
                else:
                    partial_matches.append(candidate)
            candidates = exact_matches or partial_matches
            if candidates:
                matching_trace.append(max(candidates)[1])
        if matching_trace:
            return max(matching_trace)
    if bbox_log is None:
        return fallback
    for index, entry in enumerate(bbox_log):
        if not entry or entry[0] != "fill-text" or len(entry) < 2:
            continue
        object_bbox = Rect(*[float(value) for value in entry[1]])
        overlap_width = min(block_bbox.x1, object_bbox.x1) - max(
            block_bbox.x0, object_bbox.x0
        )
        overlap_height = min(block_bbox.y1, object_bbox.y1) - max(
            block_bbox.y0, object_bbox.y0
        )
        if overlap_width >= 0 and overlap_height >= 0:
            return index
    return fallback


def _is_code_block(spans: Iterable[dict[str, Any]]) -> bool:
    span_list = list(spans)
    if not span_list:
        return False
    monospaced = sum(
        1
        for span in span_list
        if int(span.get("flags", 0)) & _MONOSPACED_FLAG
        or "mono" in str(span.get("font", "")).lower()
        or "courier" in str(span.get("font", "")).lower()
    )
    return monospaced / len(span_list) >= 0.5


def _text_run(
    span: dict[str, Any],
    *,
    char_bboxes: tuple[Rect, ...] | None = None,
) -> TextRun | None:
    text = str(span.get("text", ""))
    if not text:
        return None
    flags = int(span.get("flags", 0))
    alpha = max(0, min(255, int(span.get("alpha", 255))))
    return TextRun(
        text=text,
        bbox=_span_bbox(span),
        font_family=str(span["font"]) if span.get("font") else None,
        font_size_pt=(
            float(span["size"]) if span.get("size") is not None else None
        ),
        color=_span_color(span.get("color")),
        bold=bool(flags & _BOLD_FLAG),
        italic=bool(flags & _ITALIC_FLAG),
        opacity=alpha / 255.0,
        char_bboxes=char_bboxes,
    )


def _text_role(
    page_number: int,
    block_index: int,
    lines: list[TextLine],
    spans: Iterable[dict[str, Any]],
) -> str:
    if _is_code_block(spans):
        return "code"
    text = "".join(run.text for line in lines for run in line.runs).strip()
    if not text or text.startswith(("▪", "•")) or any(mark in text for mark in ("←", "→")):
        return "text"
    sizes = [
        round(run.font_size_pt, 1)
        for line in lines
        for run in line.runs
        if run.font_size_pt is not None
    ]
    if not sizes:
        return "text"
    common_size, _ = Counter(sizes).most_common(1)[0]
    if page_number == 1:
        return "title" if block_index in (2, 3) else "text"
    if common_size < 23.0 or len(lines) != 1:
        return "text"
    return "title"


def extract_text_elements(
    page: fitz.Page,
    page_number: int,
    bbox_log: Iterable[tuple[Any, ...]] | None = None,
) -> list[TextElement]:
    """Extract one-based page text blocks as editable text elements."""
    if page_number < 1:
        raise ValueError("page_number must be positive")

    text_dict = page.get_text("dict")
    text_trace = page.get_texttrace()
    elements: list[TextElement] = []
    for block_index, block in enumerate(text_dict.get("blocks", [])):
        if block.get("type") != 0:
            continue
        lines: list[TextLine] = []
        block_spans = [
            span
            for line in block.get("lines", [])
            for span in line.get("spans", [])
        ]
        for line in block.get("lines", []):
            runs = [
                run
                for span in line.get("spans", [])
                if (
                    run := _text_run(
                        span,
                        char_bboxes=(
                            _trace_char_bboxes(span, text_trace)
                            if any(
                                character in str(span.get("text", ""))
                                for character in ARROW_CHARS
                            )
                            else None
                        ),
                    )
                )
                is not None
            ]
            runs = normalize_list_marker_spacing(runs)
            if not runs:
                continue
            line_bbox = line.get("bbox")
            if not line_bbox or len(line_bbox) != 4:
                raise ValueError(
                    f"page {page_number} text line {block_index} has no valid bbox"
                )
            lines.append(
                TextLine(
                    bbox=Rect(*[float(value) for value in line_bbox]),
                    runs=runs,
                    z_order=_text_z_order(
                        Rect(*[float(value) for value in line_bbox]),
                        bbox_log,
                        block_index,
                        text_spans=[
                            span
                            for span in line.get("spans", [])
                            if span.get("text")
                        ],
                        text_trace=text_trace,
                    ),
                )
            )
        if not lines:
            continue
        role = _text_role(page_number, block_index, lines, block_spans)
        elements.append(
            TextElement(
                id=f"page-{page_number}-text-{block_index}",
                bbox=_block_bbox(block),
                z_order=_text_z_order(
                    _block_bbox(block),
                    bbox_log,
                    block_index,
                    text_spans=block_spans,
                    text_trace=text_trace,
                ),
                source_ref=f"page/{page_number}/text-block/{block_index}",
                confidence=1.0,
                lines=lines,
                role=role,
            )
        )
    return elements


def text_content(elements: Iterable[TextElement]) -> str:
    """Return extracted text in source reading order."""
    return "\n".join(
        "".join(run.text for run in line.runs)
        for element in elements
        for line in element.lines
    )
