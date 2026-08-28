"""Inspect PDF structure before conversion."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Callable, Iterable

import fitz


_PDF_ERRORS = (fitz.FileDataError, RuntimeError, ValueError, TypeError)


def _rounded(value: float) -> float:
    return round(float(value), 3)


def _rect_values(rect: Any) -> list[float]:
    return [
        _rounded(rect.x0),
        _rounded(rect.y0),
        _rounded(rect.x1),
        _rounded(rect.y1),
    ]


def _hash_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _parse_page_spec(spec: str, page_count: int) -> list[int]:
    """Parse one-based page numbers and inclusive ranges."""
    pages: set[int] = set()
    for part in (item.strip() for item in spec.split(",")):
        if not part:
            continue
        if "-" in part:
            start_text, end_text = (value.strip() for value in part.split("-", 1))
            start, end = int(start_text), int(end_text)
            if start > end:
                raise ValueError(f"page range is reversed: {part}")
            pages.update(range(start, end + 1))
        else:
            pages.add(int(part))
    invalid = sorted(page for page in pages if page < 1 or page > page_count)
    if invalid:
        raise ValueError(
            f"page number out of range: {invalid}; valid range is 1-{page_count}"
        )
    return sorted(pages)


def _record_probe(
    target: dict[str, Any],
    name: str,
    probe: Callable[[], Any],
) -> Any | None:
    try:
        return probe()
    except _PDF_ERRORS as error:
        target["errors"].append(f"{name}: {type(error).__name__}: {error}")
        return None


def _text_summary(page: fitz.Page, errors: list[str]) -> dict[str, Any]:
    result: dict[str, Any] = {
        "block_count": 0,
        "text_block_count": 0,
        "image_block_count": 0,
        "line_count": 0,
        "span_count": 0,
        "character_count": 0,
        "font_count": 0,
        "fonts": [],
        "alpha_values": [],
        "transparent_span_count": 0,
    }
    text_dict = _record_probe(
        {"errors": errors}, "get_text(dict)", lambda: page.get_text("dict")
    )
    if text_dict is None:
        return result

    blocks = text_dict.get("blocks", [])
    spans: list[dict[str, Any]] = []
    fonts: set[str] = set()
    for block in blocks:
        block_type = block.get("type")
        if block_type == 0:
            result["text_block_count"] += 1
            for line in block.get("lines", []):
                result["line_count"] += 1
                for span in line.get("spans", []):
                    spans.append(span)
                    font = span.get("font")
                    if font:
                        fonts.add(str(font))
        elif block_type == 1:
            result["image_block_count"] += 1

    alphas = sorted(
        {
            max(0, min(255, int(span.get("alpha", 255))))
            for span in spans
        }
    )
    result.update(
        {
            "block_count": len(blocks),
            "span_count": len(spans),
            "character_count": sum(len(str(span.get("text", ""))) for span in spans),
            "font_count": len(fonts),
            "fonts": sorted(fonts),
            "alpha_values": alphas,
            "transparent_span_count": sum(
                1 for span in spans if int(span.get("alpha", 255)) < 255
            ),
        }
    )
    return result


def _image_summary(page: fitz.Page, errors: list[str]) -> dict[str, Any]:
    result: dict[str, Any] = {
        "occurrence_count": 0,
        "xref_count": 0,
        "xrefs": [],
        "masked_count": 0,
        "image_block_count": 0,
    }
    info = _record_probe(
        {"errors": errors},
        "get_image_info",
        lambda: page.get_image_info(xrefs=True),
    )
    if info is not None:
        xrefs = sorted({int(item.get("xref", 0)) for item in info if item.get("xref")})
        result.update(
            {
                "occurrence_count": len(info),
                "xref_count": len(xrefs),
                "xrefs": xrefs,
                "masked_count": sum(1 for item in info if item.get("has-mask")),
            }
        )

    text_dict = _record_probe(
        {"errors": errors}, "get_text(dict) for image blocks", lambda: page.get_text("dict")
    )
    if text_dict is not None:
        result["image_block_count"] = sum(
            1 for block in text_dict.get("blocks", []) if block.get("type") == 1
        )
    return result


def _drawing_summary(page: fitz.Page, errors: list[str]) -> dict[str, Any]:
    result: dict[str, Any] = {
        "count": 0,
        "types": {},
        "filled_count": 0,
        "stroked_count": 0,
        "transparent_fill_count": 0,
        "transparent_stroke_count": 0,
        "fully_transparent_fill_count": 0,
        "fully_transparent_stroke_count": 0,
        "fill_opacity_values": [],
        "stroke_opacity_values": [],
        "seqno_count": 0,
    }
    drawings = _record_probe(
        {"errors": errors}, "get_drawings", lambda: page.get_drawings()
    )
    if drawings is None:
        return result

    types = Counter(str(item.get("type", "unknown")) for item in drawings)
    fill_opacities = sorted(
        {
            _rounded(float(item.get("fill_opacity", 1.0)))
            for item in drawings
            if item.get("fill") is not None
        }
    )
    stroke_opacities = sorted(
        {
            _rounded(float(item.get("stroke_opacity", 1.0)))
            for item in drawings
            if item.get("color") is not None
        }
    )
    result.update(
        {
            "count": len(drawings),
            "types": dict(sorted(types.items())),
            "filled_count": sum(1 for item in drawings if item.get("fill") is not None),
            "stroked_count": sum(
                1 for item in drawings if item.get("color") is not None
            ),
            "transparent_fill_count": sum(
                1
                for item in drawings
                if item.get("fill") is not None
                and 0.0 < float(item.get("fill_opacity", 1.0)) < 1.0
            ),
            "transparent_stroke_count": sum(
                1
                for item in drawings
                if item.get("color") is not None
                and 0.0 < float(item.get("stroke_opacity", 1.0)) < 1.0
            ),
            "fully_transparent_fill_count": sum(
                1
                for item in drawings
                if item.get("fill") is not None
                and float(item.get("fill_opacity", 1.0)) == 0.0
            ),
            "fully_transparent_stroke_count": sum(
                1
                for item in drawings
                if item.get("color") is not None
                and float(item.get("stroke_opacity", 1.0)) == 0.0
            ),
            "fill_opacity_values": fill_opacities,
            "stroke_opacity_values": stroke_opacities,
            "seqno_count": sum(1 for item in drawings if item.get("seqno") is not None),
        }
    )
    return result


def _page_summary(page: fitz.Page, index: int) -> dict[str, Any]:
    errors: list[str] = []
    rect = page.rect
    crop_box = page.cropbox
    text = _text_summary(page, errors)
    images = _image_summary(page, errors)
    drawings = _drawing_summary(page, errors)
    bbox_log = _record_probe(
        {"errors": errors}, "get_bboxlog", lambda: page.get_bboxlog()
    )
    transparency = {
        "text_transparent_span_count": text["transparent_span_count"],
        "drawing_transparent_fill_count": drawings["transparent_fill_count"],
        "drawing_transparent_stroke_count": drawings["transparent_stroke_count"],
        "masked_image_count": images["masked_count"],
        "has_transparency": any(
            (
                text["transparent_span_count"],
                drawings["transparent_fill_count"],
                drawings["transparent_stroke_count"],
                images["masked_count"],
            )
        ),
    }
    return {
        "index": index,
        "rect_pt": _rect_values(rect),
        "crop_box_pt": _rect_values(crop_box),
        "width_pt": _rounded(rect.width),
        "height_pt": _rounded(rect.height),
        "rotation": int(page.rotation),
        "text": text,
        "images": images,
        "drawings": drawings,
        "z_order": {
            "bboxlog_count": len(bbox_log) if bbox_log is not None else None,
            "drawing_seqno_count": drawings["seqno_count"],
        },
        "transparency": transparency,
        "errors": errors,
    }


def inspect_pdf(
    path: Path,
    *,
    pages: Iterable[int] | None = None,
    expected_pages: int | None = None,
) -> dict[str, Any]:
    """Return a JSON-serializable structural report for a PDF."""
    path = path.expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(path)
    if not path.stat().st_size:
        raise ValueError(f"empty PDF file: {path}")

    report: dict[str, Any] = {
        "schema_version": 1,
        "source": {
            "path": str(path),
            "name": path.name,
            "size_bytes": path.stat().st_size,
            "sha256": _hash_file(path),
        },
        "document": {
            "page_count": None,
            "expected_page_count": expected_pages,
            "page_size_summary": {},
            "rotation_summary": {},
        },
        "pages": [],
        "errors": [],
        "warnings": [],
        "status": "failed",
    }

    try:
        document = fitz.open(path)
    except _PDF_ERRORS as error:
        report["errors"].append(f"open: {type(error).__name__}: {error}")
        return report

    with document:
        report["document"]["page_count"] = document.page_count
        if expected_pages is not None and document.page_count != expected_pages:
            report["errors"].append(
                f"page count mismatch: expected {expected_pages}, got {document.page_count}"
            )
        selected_pages = (
            list(pages)
            if pages is not None
            else list(range(1, document.page_count + 1))
        )
        for index in selected_pages:
            if index < 1 or index > document.page_count:
                report["errors"].append(
                    f"page number out of range: {index}; valid range is 1-{document.page_count}"
                )
                continue
            report["pages"].append(_page_summary(document[index - 1], index))

    page_sizes = Counter(
        f'{page["width_pt"]}x{page["height_pt"]}' for page in report["pages"]
    )
    rotations = Counter(str(page["rotation"]) for page in report["pages"])
    report["document"]["page_size_summary"] = dict(sorted(page_sizes.items()))
    report["document"]["rotation_summary"] = dict(sorted(rotations.items()))
    page_errors = [
        f'page {page["index"]}: {error}'
        for page in report["pages"]
        for error in page["errors"]
    ]
    report["errors"].extend(page_errors)
    report["status"] = "passed" if not report["errors"] else "failed"
    return report


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="input PDF path")
    parser.add_argument(
        "--output",
        type=Path,
        help="JSON report path; stdout is used when omitted",
    )
    parser.add_argument(
        "--pages",
        help="one-based pages or inclusive ranges, for example 1,40,100-105",
    )
    parser.add_argument(
        "--expected-pages",
        type=int,
        help="fail the report if the PDF page count differs",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    try:
        expected_pages = args.expected_pages
        page_spec = None
        if args.pages:
            with fitz.open(args.input) as document:
                page_spec = _parse_page_spec(args.pages, document.page_count)
        report = inspect_pdf(
            args.input,
            pages=page_spec,
            expected_pages=expected_pages,
        )
    except (OSError, ValueError, fitz.FileDataError) as error:
        parser.error(str(error))
        return 2

    payload = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(payload, encoding="utf-8")
    else:
        sys.stdout.write(payload)
    return 0 if report["status"] == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
