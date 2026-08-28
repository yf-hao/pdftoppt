"""Recover text from rasterized tables with a local Tesseract fallback."""

from __future__ import annotations

import csv
import io
import re
import shutil
import subprocess
import tempfile
from bisect import bisect_right
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Iterable

from PIL import Image

from .layout_detect import (
    TableCandidate,
    classify_raster_image,
    detect_table_candidates,
)
from .model import ImageElement, PageModel, Rect, TableElement


class TableOCRUnavailable(RuntimeError):
    """Raised when the local OCR executable or language data is unavailable."""


class TableOCRError(RuntimeError):
    """Raised when Tesseract cannot process a table image."""


@dataclass(frozen=True)
class OCRWord:
    text: str
    left: float
    top: float
    width: float
    height: float
    confidence: float

    @property
    def center(self) -> tuple[float, float]:
        return (self.left + self.width / 2, self.top + self.height / 2)


@dataclass(frozen=True)
class OCRCell:
    row: int
    column: int
    bbox: Rect
    text: str
    confidence: float


@dataclass(frozen=True)
class TableOCRResult:
    cells: tuple[OCRCell, ...]
    confidence: float
    warnings: tuple[str, ...] = ()


def _tesseract_path() -> str:
    executable = shutil.which("tesseract")
    if executable is None:
        raise TableOCRUnavailable(
            "Tesseract is required for raster table text recovery but was not found"
        )
    return executable


def _run_tesseract(
    image_data: bytes,
    *,
    language: str,
    tessdata_dir: Path | None,
    page_segmentation_mode: int,
    timeout_seconds: float,
) -> list[OCRWord]:
    executable = _tesseract_path()
    if timeout_seconds <= 0:
        raise ValueError("OCR timeout must be positive")
    with tempfile.TemporaryDirectory(
        prefix=".pdftoppt-ocr-",
        dir=Path.cwd(),
    ) as temporary_directory:
        image_path = Path(temporary_directory) / "table.png"
        image_path.write_bytes(image_data)
        command = [
            executable,
            str(image_path),
            "stdout",
            "-l",
            language,
            "--psm",
            str(page_segmentation_mode),
            "-c",
            "tessedit_create_tsv=1",
        ]
        if tessdata_dir is not None:
            command.extend(["--tessdata-dir", str(tessdata_dir)])
        try:
            completed = subprocess.run(
                command,
                check=False,
                capture_output=True,
                timeout=timeout_seconds,
                encoding="utf-8",
                errors="replace",
            )
        except subprocess.TimeoutExpired as error:
            raise TableOCRError(
                f"Tesseract timed out after {timeout_seconds:g} seconds"
            ) from error
        if completed.returncode != 0:
            detail = completed.stderr.strip() or "no diagnostic output"
            raise TableOCRError(
                f"Tesseract failed for language {language!r}: {detail}"
            )
        return _parse_tsv(completed.stdout)


def _parse_tsv(tsv: str) -> list[OCRWord]:
    words: list[OCRWord] = []
    reader = csv.DictReader(io.StringIO(tsv), delimiter="\t")
    required = {"level", "left", "top", "width", "height", "conf", "text"}
    if reader.fieldnames is None or not required.issubset(reader.fieldnames):
        raise TableOCRError("Tesseract did not return the expected TSV columns")
    for row in reader:
        if row.get("level") != "5":
            continue
        text = (row.get("text") or "").strip()
        if not text:
            continue
        try:
            words.append(
                OCRWord(
                    text=text,
                    left=float(row["left"]),
                    top=float(row["top"]),
                    width=float(row["width"]),
                    height=float(row["height"]),
                    confidence=max(0.0, min(100.0, float(row["conf"]))),
                )
            )
        except (KeyError, TypeError, ValueError) as error:
            raise TableOCRError("Tesseract returned an invalid TSV row") from error
    return words


def _cell_index(
    center: tuple[float, float],
    candidate: TableCandidate,
    image_size: tuple[int, int],
) -> tuple[int, int] | None:
    image_width, image_height = image_size
    x_pt = candidate.bbox.x0 + center[0] / image_width * candidate.bbox.width
    y_pt = candidate.bbox.y0 + center[1] / image_height * candidate.bbox.height
    row = bisect_right(candidate.row_lines, y_pt) - 1
    column = bisect_right(candidate.column_lines, x_pt) - 1
    if not (0 <= row < candidate.rows and 0 <= column < candidate.columns):
        return None
    return row, column


def _join_words(words: Iterable[OCRWord]) -> tuple[str, float]:
    ordered = sorted(words, key=lambda word: (word.left, word.top))
    if not ordered:
        return "", 0.0
    raw = " ".join(word.text for word in ordered)
    if any("\u4e00" <= character <= "\u9fff" for character in raw):
        text = re.sub(r"\s+", "", raw)
    else:
        text = re.sub(r"\s+([.,;:!?()[\]{}])", r"\1", raw)
        text = re.sub(r"([.(\[])\s+", r"\1", text)
        text = re.sub(r"\s+", " ", text).strip()
    return text, max(word.confidence for word in ordered) / 100.0


def _pass_cells(
    words: Iterable[OCRWord],
    candidate: TableCandidate,
    image_size: tuple[int, int],
) -> dict[tuple[int, int], tuple[str, float]]:
    grouped: dict[tuple[int, int], list[OCRWord]] = {}
    for word in words:
        cell = _cell_index(word.center, candidate, image_size)
        if cell is not None:
            grouped.setdefault(cell, []).append(word)
    return {cell: _join_words(items) for cell, items in grouped.items()}


def _cell_bbox(candidate: TableCandidate, row: int, column: int) -> Rect:
    return Rect(
        candidate.column_lines[column],
        candidate.row_lines[row],
        candidate.column_lines[column + 1],
        candidate.row_lines[row + 1],
    )


def recover_table_text(
    image_data: bytes,
    candidate: TableCandidate,
    *,
    tessdata_dir: str | Path | None = None,
    timeout_seconds: float = 60.0,
) -> TableOCRResult:
    """Run local OCR and map recognized words into detected table cells."""
    if not image_data:
        raise TableOCRError("raster table image is empty")
    with Image.open(io.BytesIO(image_data)) as image:
        image_size = image.size
    data_dir = Path(tessdata_dir).resolve() if tessdata_dir is not None else None
    primary_words = _run_tesseract(
        image_data,
        language="chi_sim",
        tessdata_dir=data_dir,
        page_segmentation_mode=6,
        timeout_seconds=timeout_seconds,
    )
    warnings: list[str] = []
    primary = _pass_cells(primary_words, candidate, image_size)
    try:
        secondary_words = _run_tesseract(
            image_data,
            language="eng",
            tessdata_dir=None,
            page_segmentation_mode=6,
            timeout_seconds=timeout_seconds,
        )
        secondary = _pass_cells(secondary_words, candidate, image_size)
    except TableOCRUnavailable:
        raise
    except TableOCRError as error:
        secondary = {}
        warnings.append(str(error))
    try:
        agreement_words = _run_tesseract(
            image_data,
            language="eng",
            tessdata_dir=None,
            page_segmentation_mode=7,
            timeout_seconds=timeout_seconds,
        )
        agreement = _pass_cells(agreement_words, candidate, image_size)
    except TableOCRUnavailable:
        raise
    except TableOCRError as error:
        agreement = {}
        warnings.append(str(error))

    cells: list[OCRCell] = []
    for row in range(candidate.rows):
        for column in range(candidate.columns):
            key = (row, column)
            selected = primary.get(key, ("", 0.0))
            alternative = secondary.get(key, ("", 0.0))
            repeated = agreement.get(key, ("", 0.0))
            alternative_is_code = alternative[0] and _is_code_text(alternative[0])
            primary_is_code = primary.get(key, ("", 0.0))[0] and _is_code_text(
                primary.get(key, ("", 0.0))[0]
            )
            if row > 0 and alternative_is_code and (primary_is_code or not selected[0]):
                selected = alternative
            elif not selected[0] and alternative[0]:
                selected = alternative
            if (
                selected[0]
                and alternative[0] == repeated[0]
                and _is_code_text(selected[0])
            ):
                selected = (selected[0], max(selected[1], 0.8))
            cells.append(
                OCRCell(
                    row=row,
                    column=column,
                    bbox=_cell_bbox(candidate, row, column),
                    text=selected[0],
                    confidence=selected[1],
                )
            )
    populated = [cell.confidence for cell in cells if cell.text]
    confidence = sum(populated) / len(populated) if populated else 0.0
    return TableOCRResult(
        cells=tuple(cells),
        confidence=confidence,
        warnings=tuple(warnings),
    )


def _is_code_text(text: str) -> bool:
    return bool(
        re.fullmatch(r"[A-Za-z0-9_.$()[\]{};,:+\-*/<>=!?'\s]+", text)
        and any(character.isalpha() for character in text)
    )


def table_element_from_ocr(
    image: ImageElement,
    result: TableOCRResult,
    candidate: TableCandidate,
    *,
    minimum_confidence: float = 0.75,
) -> TableElement:
    """Create a native table element, retaining confidence for fallback decisions."""
    if not 0.0 <= minimum_confidence <= 1.0:
        raise ValueError("minimum_confidence must be between 0 and 1")
    return TableElement(
        id=f"{image.id}-table",
        bbox=image.bbox,
        z_order=image.z_order,
        opacity=image.opacity,
        source_ref=image.source_ref,
        confidence=result.confidence,
        fallback_mode=(
            "none" if result.confidence >= minimum_confidence else "element"
        ),
        rows=candidate.rows,
        columns=candidate.columns,
        cells=[
            {
                "row": cell.row,
                "column": cell.column,
                "bbox": cell.bbox.to_dict(),
                "text": cell.text,
                "confidence": cell.confidence,
            }
            for cell in result.cells
        ],
        borders=[
            {
                "row_lines": list(candidate.row_lines),
                "column_lines": list(candidate.column_lines),
            }
        ],
    )


def _validate_ocr_result(
    result: TableOCRResult,
    candidate: TableCandidate,
) -> str | None:
    """Reject OCR payloads that are structurally implausible for a table."""
    populated = [cell for cell in result.cells if cell.text]
    if not populated:
        return "ocr_no_cell_text"
    maximum_cell_chars = 512
    maximum_total_chars = max(2048, candidate.rows * candidate.columns * 160)
    if any(len(cell.text) > maximum_cell_chars for cell in populated):
        return "ocr_cell_text_overflow"
    if sum(len(cell.text) for cell in populated) > maximum_total_chars:
        return "ocr_payload_overflow"
    if any("\ufffd" in cell.text for cell in populated):
        return "ocr_invalid_character"
    return None


def recover_page_tables(
    page: PageModel,
    *,
    tessdata_dir: str | Path | None = None,
    minimum_confidence: float = 0.75,
    timeout_seconds: float = 60.0,
) -> tuple[PageModel, list[dict[str, object]]]:
    """Replace high-confidence raster tables and report all OCR outcomes."""
    images = {
        element.id: element
        for element in page.elements
        if isinstance(element, ImageElement)
    }
    classifications = {
        image.id: classify_raster_image(image, page)
        for image in images.values()
    }
    report: list[dict[str, object]] = []
    for image in images.values():
        classification = classifications[image.id]
        if classification.classification not in {
            "page_content_image",
            "ambiguous_image",
        }:
            continue
        report.append(
            {
                "source_image_id": image.id,
                "classification": classification.classification,
                "status": "preserved",
                "reason": classification.reason,
                "area_ratio": round(classification.area_ratio, 4),
                "grid_regularity": round(classification.grid_regularity, 4),
            }
        )
    replacements: dict[str, TableElement] = {}
    for candidate in detect_table_candidates(page, classifications):
        if candidate.source_image_id is None or candidate.source_image_id not in images:
            continue
        image = images[candidate.source_image_id]
        classification = classifications[image.id]
        try:
            result = recover_table_text(
                image.image_data or b"",
                candidate,
                tessdata_dir=tessdata_dir,
                timeout_seconds=timeout_seconds,
            )
            table = table_element_from_ocr(
                image,
                result,
                candidate,
                minimum_confidence=minimum_confidence,
            )
            validation_error = _validate_ocr_result(result, candidate)
            if validation_error is not None:
                report.append(
                    {
                        "source_image_id": image.id,
                        "classification": classification.classification,
                        "status": "preserved",
                        "reason": validation_error,
                        "area_ratio": round(classification.area_ratio, 4),
                        "grid_regularity": round(classification.grid_regularity, 4),
                    }
                )
                continue
            report_entry: dict[str, object] = {
                "source_image_id": image.id,
                "classification": classification.classification,
                "status": "replaced" if table.fallback_mode.value == "none" else "fallback",
                "confidence": result.confidence,
                "area_ratio": round(classification.area_ratio, 4),
                "grid_regularity": round(classification.grid_regularity, 4),
                "cells": [
                    {
                        "row": cell.row,
                        "column": cell.column,
                        "text": cell.text,
                        "confidence": cell.confidence,
                    }
                    for cell in result.cells
                    if cell.text
                ],
            }
            if result.warnings:
                report_entry["warnings"] = list(result.warnings)
            report.append(report_entry)
            if table.fallback_mode.value == "none":
                replacements[image.id] = table
        except (TableOCRUnavailable, TableOCRError) as error:
            report.append(
                {
                    "source_image_id": image.id,
                    "classification": classification.classification,
                    "status": "fallback",
                    "confidence": 0.0,
                    "area_ratio": round(classification.area_ratio, 4),
                    "grid_regularity": round(classification.grid_regularity, 4),
                    "error": str(error),
                }
            )
    elements = [
        replacements[element.id] if element.id in replacements else element
        for element in page.elements
    ]
    elements.sort(key=lambda element: (element.z_order, element.id))
    return replace(page, elements=elements), report
