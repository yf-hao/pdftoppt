"""Batch PDF to PPTX conversion with page-level reporting."""

from __future__ import annotations

import argparse
import json
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Sequence

import fitz

from .fallback import materialize_fallbacks
from .model import DocumentModel, FallbackMode, PageModel
from .pdf_model import page_to_model
from .pptx_render import render_document
from .table_ocr import recover_page_tables


_PAGE_ERRORS = (fitz.FileDataError, OSError, RuntimeError, TypeError, ValueError)


def _print_progress(message: str) -> None:
    print(f"[pdftoppt] {message}", file=sys.stderr, flush=True)


def parse_page_spec(spec: str, page_count: int) -> list[int]:
    """Parse one-based page numbers and inclusive ranges."""
    if not spec.strip():
        raise ValueError("page specification must not be empty")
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
    if not pages:
        raise ValueError("page specification contains no pages")
    invalid = sorted(page for page in pages if page < 1 or page > page_count)
    if invalid:
        raise ValueError(
            f"page number out of range: {invalid}; valid range is 1-{page_count}"
        )
    return sorted(pages)


def _page_report(
    page: PageModel,
    *,
    ocr: list[dict[str, object]],
    elapsed_seconds: float,
) -> dict[str, Any]:
    fallback_elements = [
        element for element in page.elements if element.fallback_mode is not FallbackMode.NONE
    ]
    return {
        "page": page.index,
        "status": "ok",
        "element_count": len(page.elements),
        "fallback_count": len(fallback_elements),
        "fallback_ids": [element.id for element in fallback_elements],
        "ocr": ocr,
        "elapsed_seconds": round(elapsed_seconds, 3),
    }


@dataclass
class ConversionResult:
    """Result and report locations for one conversion request."""

    output_path: Path | None
    report_path: Path
    success: bool
    report: dict[str, Any]


def convert_pdf(
    input_path: str | Path,
    output_path: str | Path,
    *,
    pages: Sequence[int] | None = None,
    page_spec: str | None = None,
    tessdata_dir: str | Path | None = None,
    minimum_confidence: float = 0.75,
    fallback_scale: float = 2.0,
    report_path: str | Path | None = None,
    progress_callback: Callable[[str], None] | None = None,
) -> ConversionResult:
    """Convert selected pages and always write a page-level JSON report."""
    source = Path(input_path).resolve()
    output = Path(output_path).resolve()
    report_file = (
        Path(report_path).resolve()
        if report_path is not None
        else output.with_suffix(".report.json")
    )
    if pages is not None and page_spec is not None:
        raise ValueError("pages and page_spec are mutually exclusive")
    if fallback_scale <= 0:
        raise ValueError("fallback_scale must be positive")

    report: dict[str, Any] = {
        "input": str(source),
        "output": str(output),
        "status": "failed",
        "requested_pages": [],
        "pages": [],
        "errors": [],
    }
    output_created = False
    temporary_output = output.with_name(f".{output.name}.tmp")
    try:
        with fitz.open(source) as document:
            selected_pages = (
                parse_page_spec(page_spec, document.page_count)
                if page_spec is not None
                else list(pages) if pages is not None else list(range(1, document.page_count + 1))
            )
            invalid = sorted(
                page for page in selected_pages
                if page < 1 or page > document.page_count
            )
            if invalid:
                raise ValueError(
                    f"page number out of range: {invalid}; valid range is 1-{document.page_count}"
                )
            if not selected_pages:
                raise ValueError("at least one page must be selected")
            report["requested_pages"] = selected_pages
            converted_pages: list[PageModel] = []
            total_pages = len(selected_pages)
            for position, page_number in enumerate(selected_pages, start=1):
                if progress_callback is not None:
                    progress_callback(
                        f"processing page {position}/{total_pages} (PDF page {page_number})"
                    )
                started = time.monotonic()
                try:
                    model = page_to_model(document, page_number)
                    if progress_callback is not None:
                        progress_callback(
                            f"checking table OCR for page {position}/{total_pages}"
                        )
                    model, ocr_report = recover_page_tables(
                        model,
                        tessdata_dir=tessdata_dir,
                        minimum_confidence=minimum_confidence,
                    )
                    if progress_callback is not None:
                        progress_callback(
                            f"checking image fallbacks for page {position}/{total_pages}"
                        )
                    model = materialize_fallbacks(
                        document[page_number - 1],
                        model,
                        scale=fallback_scale,
                    )
                    converted_pages.append(model)
                    report["pages"].append(
                        _page_report(
                            model,
                            ocr=ocr_report,
                            elapsed_seconds=time.monotonic() - started,
                        )
                    )
                except _PAGE_ERRORS as error:
                    report["pages"].append(
                        {
                            "page": page_number,
                            "status": "failed",
                            "error": f"{type(error).__name__}: {error}",
                            "elapsed_seconds": round(time.monotonic() - started, 3),
                        }
                    )
                    report["errors"].append(
                        f"page {page_number}: {type(error).__name__}: {error}"
                    )
            if report["errors"]:
                report["message"] = "conversion stopped before PPTX rendering because pages failed"
            else:
                if progress_callback is not None:
                    progress_callback(f"rendering {total_pages} pages to PPTX")
                document_model = DocumentModel(
                    source_path=str(source),
                    pages=converted_pages,
                )
                render_document(document_model, temporary_output)
                temporary_output.replace(output)
                output_created = True
                report["status"] = "ok"
                report["converted_page_count"] = len(converted_pages)
    except _PAGE_ERRORS as error:
        temporary_output.unlink(missing_ok=True)
        report["errors"].append(f"{type(error).__name__}: {error}")
        report["message"] = "conversion could not be started"

    if not output_created:
        report["output"] = None
    report_file.parent.mkdir(parents=True, exist_ok=True)
    report_file.write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return ConversionResult(
        output_path=output if output_created else None,
        report_path=report_file,
        success=output_created and not report["errors"],
        report=report,
    )


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="source PDF")
    parser.add_argument("output", type=Path, help="output PPTX")
    parser.add_argument("--pages", help="one-based pages and ranges, for example 1,7,40-41")
    parser.add_argument("--tessdata-dir", type=Path)
    parser.add_argument("--minimum-confidence", type=float, default=0.75)
    parser.add_argument("--fallback-scale", type=float, default=2.0)
    parser.add_argument("--report", type=Path)
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    try:
        result = convert_pdf(
            args.input,
            args.output,
            page_spec=args.pages,
            tessdata_dir=args.tessdata_dir,
            minimum_confidence=args.minimum_confidence,
            fallback_scale=args.fallback_scale,
            report_path=args.report,
            progress_callback=_print_progress,
        )
    except ValueError as error:
        print(f"error: {error}")
        return 2
    print(result.report_path)
    if not result.success:
        for error in result.report["errors"]:
            print(f"error: {error}")
        return 1
    print(result.output_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
