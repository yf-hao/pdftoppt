"""Intermediate document model shared by PDF extraction and PPTX rendering."""

from __future__ import annotations

import base64
import math
from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Mapping


EMU_PER_POINT = 12_700


def _finite(value: float, field_name: str) -> float:
    value = float(value)
    if not math.isfinite(value):
        raise ValueError(f"{field_name} must be finite")
    return value


def _opacity(value: float, field_name: str) -> float:
    value = _finite(value, field_name)
    if not 0.0 <= value <= 1.0:
        raise ValueError(f"{field_name} must be between 0 and 1")
    return value


def pt_to_emu(value: float) -> int:
    """Convert PDF points to integer English Metric Units."""
    return round(_finite(value, "point value") * EMU_PER_POINT)


def emu_to_pt(value: int | float) -> float:
    """Convert English Metric Units to PDF points."""
    return _finite(value, "EMU value") / EMU_PER_POINT


@dataclass(frozen=True)
class Rect:
    x0: float
    y0: float
    x1: float
    y1: float

    def __post_init__(self) -> None:
        values = (
            _finite(self.x0, "x0"),
            _finite(self.y0, "y0"),
            _finite(self.x1, "x1"),
            _finite(self.y1, "y1"),
        )
        if values[2] < values[0] or values[3] < values[1]:
            raise ValueError("rectangle maximums must not be smaller than minimums")

    @property
    def width(self) -> float:
        return self.x1 - self.x0

    @property
    def height(self) -> float:
        return self.y1 - self.y0

    def to_emu(self) -> tuple[int, int, int, int]:
        return (pt_to_emu(self.x0), pt_to_emu(self.y0), pt_to_emu(self.x1), pt_to_emu(self.y1))

    def to_dict(self) -> dict[str, float]:
        return {"x0": self.x0, "y0": self.y0, "x1": self.x1, "y1": self.y1}

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> Rect:
        return cls(
            x0=float(value["x0"]),
            y0=float(value["y0"]),
            x1=float(value["x1"]),
            y1=float(value["y1"]),
        )


@dataclass(frozen=True)
class Color:
    red: int
    green: int
    blue: int

    def __post_init__(self) -> None:
        if any(not 0 <= value <= 255 for value in (self.red, self.green, self.blue)):
            raise ValueError("RGB values must be between 0 and 255")

    def to_hex(self) -> str:
        return f"{self.red:02X}{self.green:02X}{self.blue:02X}"

    def to_dict(self) -> dict[str, int]:
        return {"red": self.red, "green": self.green, "blue": self.blue}

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> Color:
        return cls(
            red=int(value["red"]),
            green=int(value["green"]),
            blue=int(value["blue"]),
        )


class ElementKind(str, Enum):
    TEXT = "text"
    IMAGE = "image"
    SHAPE = "shape"
    TABLE = "table"
    RASTER = "raster"


class FallbackMode(str, Enum):
    NONE = "none"
    ELEMENT = "element"
    REGION = "region"
    PAGE = "page"


@dataclass
class TextRun:
    text: str
    bbox: Rect | None = None
    font_family: str | None = None
    font_size_pt: float | None = None
    color: Color | None = None
    bold: bool = False
    italic: bool = False
    opacity: float = 1.0
    char_bboxes: tuple[Rect, ...] | None = None

    def __post_init__(self) -> None:
        if not self.text:
            raise ValueError("text run must not be empty")
        if self.font_size_pt is not None:
            _finite(self.font_size_pt, "font_size_pt")
            if self.font_size_pt <= 0:
                raise ValueError("font_size_pt must be positive")
        self.opacity = _opacity(self.opacity, "text run opacity")

    def to_dict(self) -> dict[str, Any]:
        return {
            "text": self.text,
            "bbox": self.bbox.to_dict() if self.bbox else None,
            "font_family": self.font_family,
            "font_size_pt": self.font_size_pt,
            "color": self.color.to_dict() if self.color else None,
            "bold": self.bold,
            "italic": self.italic,
            "opacity": self.opacity,
            "char_bboxes": (
                [bbox.to_dict() for bbox in self.char_bboxes]
                if self.char_bboxes is not None
                else None
            ),
        }

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> TextRun:
        color = value.get("color")
        return cls(
            text=str(value["text"]),
            bbox=Rect.from_dict(value["bbox"]) if value.get("bbox") else None,
            font_family=value.get("font_family"),
            font_size_pt=value.get("font_size_pt"),
            color=Color.from_dict(color) if color else None,
            bold=bool(value.get("bold", False)),
            italic=bool(value.get("italic", False)),
            opacity=float(value.get("opacity", 1.0)),
            char_bboxes=(
                tuple(Rect.from_dict(bbox) for bbox in value["char_bboxes"])
                if value.get("char_bboxes") is not None
                else None
            ),
        )


@dataclass
class TextLine:
    bbox: Rect
    runs: list[TextRun] = field(default_factory=list)
    z_order: int | None = None

    def __post_init__(self) -> None:
        if not self.runs:
            raise ValueError("text line must contain at least one run")
        if self.z_order is not None:
            self.z_order = int(self.z_order)

    def to_dict(self) -> dict[str, Any]:
        return {
            "bbox": self.bbox.to_dict(),
            "runs": [run.to_dict() for run in self.runs],
            "z_order": self.z_order,
        }

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> TextLine:
        return cls(
            bbox=Rect.from_dict(value["bbox"]),
            runs=[TextRun.from_dict(run) for run in value.get("runs", [])],
            z_order=int(value["z_order"]) if value.get("z_order") is not None else None,
        )


@dataclass
class Element:
    id: str
    bbox: Rect
    rotation: float = 0.0
    z_order: int = 0
    opacity: float = 1.0
    source_ref: str | None = None
    confidence: float | None = None
    fallback_mode: FallbackMode = FallbackMode.NONE

    kind: ElementKind = field(init=False)

    def __post_init__(self) -> None:
        if not self.id:
            raise ValueError("element id must not be empty")
        self.rotation = _finite(self.rotation, "rotation")
        self.opacity = _opacity(self.opacity, "element opacity")
        if self.confidence is not None:
            self.confidence = _opacity(self.confidence, "confidence")
        if not isinstance(self.fallback_mode, FallbackMode):
            self.fallback_mode = FallbackMode(self.fallback_mode)

    def _base_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "bbox": self.bbox.to_dict(),
            "rotation": self.rotation,
            "z_order": self.z_order,
            "opacity": self.opacity,
            "source_ref": self.source_ref,
            "confidence": self.confidence,
            "fallback_mode": self.fallback_mode.value,
        }

    def to_dict(self) -> dict[str, Any]:
        raise NotImplementedError


@dataclass
class TextElement(Element):
    lines: list[TextLine] = field(default_factory=list)
    text_opacity: float = 1.0
    alignment: str | None = None
    line_spacing_pt: float | None = None
    role: str = "text"

    kind: ElementKind = field(init=False, default=ElementKind.TEXT)

    def __post_init__(self) -> None:
        super().__post_init__()
        if not self.lines:
            raise ValueError("text element must contain at least one line")
        self.text_opacity = _opacity(self.text_opacity, "text opacity")
        if self.line_spacing_pt is not None:
            _finite(self.line_spacing_pt, "line_spacing_pt")
        if not self.role:
            raise ValueError("text role must not be empty")

    def to_dict(self) -> dict[str, Any]:
        result = self._base_dict()
        result.update(
            {
                "kind": self.kind.value,
                "lines": [line.to_dict() for line in self.lines],
                "text_opacity": self.text_opacity,
                "alignment": self.alignment,
                "line_spacing_pt": self.line_spacing_pt,
                "role": self.role,
            }
        )
        return result


@dataclass
class ImageElement(Element):
    image_data: bytes | None = None
    source_xref: int | None = None
    transform: tuple[float, ...] | None = None
    crop: Rect | None = None
    alpha_mask: bytes | None = None
    image_opacity: float = 1.0

    kind: ElementKind = field(init=False, default=ElementKind.IMAGE)

    def __post_init__(self) -> None:
        super().__post_init__()
        if self.image_data is None and self.source_xref is None:
            raise ValueError("image element needs image_data or source_xref")
        self.image_opacity = _opacity(self.image_opacity, "image opacity")

    def to_dict(self) -> dict[str, Any]:
        result = self._base_dict()
        result.update(
            {
                "kind": self.kind.value,
                "image_data": (
                    base64.b64encode(self.image_data).decode("ascii")
                    if self.image_data is not None
                    else None
                ),
                "source_xref": self.source_xref,
                "transform": list(self.transform) if self.transform else None,
                "crop": self.crop.to_dict() if self.crop else None,
                "alpha_mask": (
                    base64.b64encode(self.alpha_mask).decode("ascii")
                    if self.alpha_mask is not None
                    else None
                ),
                "image_opacity": self.image_opacity,
            }
        )
        return result


@dataclass
class ShapeElement(Element):
    shape_type: str = "path"
    path: list[dict[str, Any]] = field(default_factory=list)
    fill_color: Color | None = None
    fill_opacity: float = 1.0
    stroke_color: Color | None = None
    stroke_opacity: float = 1.0
    stroke_width_pt: float = 0.0
    dash_style: str | None = None

    kind: ElementKind = field(init=False, default=ElementKind.SHAPE)

    def __post_init__(self) -> None:
        super().__post_init__()
        self.fill_opacity = _opacity(self.fill_opacity, "fill opacity")
        self.stroke_opacity = _opacity(self.stroke_opacity, "stroke opacity")
        self.stroke_width_pt = _finite(self.stroke_width_pt, "stroke_width_pt")
        if self.stroke_width_pt < 0:
            raise ValueError("stroke_width_pt must not be negative")

    def to_dict(self) -> dict[str, Any]:
        result = self._base_dict()
        result.update(
            {
                "kind": self.kind.value,
                "shape_type": self.shape_type,
                "path": self.path,
                "fill_color": self.fill_color.to_dict() if self.fill_color else None,
                "fill_opacity": self.fill_opacity,
                "stroke_color": (
                    self.stroke_color.to_dict() if self.stroke_color else None
                ),
                "stroke_opacity": self.stroke_opacity,
                "stroke_width_pt": self.stroke_width_pt,
                "dash_style": self.dash_style,
            }
        )
        return result


@dataclass
class TableElement(Element):
    rows: int = 0
    columns: int = 0
    cells: list[dict[str, Any]] = field(default_factory=list)
    borders: list[dict[str, Any]] = field(default_factory=list)
    cell_backgrounds: list[dict[str, Any]] = field(default_factory=list)

    kind: ElementKind = field(init=False, default=ElementKind.TABLE)

    def __post_init__(self) -> None:
        super().__post_init__()
        if self.rows <= 0 or self.columns <= 0:
            raise ValueError("table rows and columns must be positive")

    def to_dict(self) -> dict[str, Any]:
        result = self._base_dict()
        result.update(
            {
                "kind": self.kind.value,
                "rows": self.rows,
                "columns": self.columns,
                "cells": self.cells,
                "borders": self.borders,
                "cell_backgrounds": self.cell_backgrounds,
            }
        )
        return result


@dataclass
class RasterElement(Element):
    image_data: bytes = b""
    reason: str = ""
    source_elements: list[str] = field(default_factory=list)

    kind: ElementKind = field(init=False, default=ElementKind.RASTER)

    def __post_init__(self) -> None:
        super().__post_init__()
        if not self.image_data:
            raise ValueError("raster fallback image_data must not be empty")
        if not self.reason:
            raise ValueError("raster fallback reason must not be empty")

    def to_dict(self) -> dict[str, Any]:
        result = self._base_dict()
        result.update(
            {
                "kind": self.kind.value,
                "image_data": base64.b64encode(self.image_data).decode("ascii"),
                "reason": self.reason,
                "source_elements": self.source_elements,
            }
        )
        return result


def element_from_dict(value: Mapping[str, Any]) -> Element:
    kind = ElementKind(value["kind"])
    base = {
        "id": str(value["id"]),
        "bbox": Rect.from_dict(value["bbox"]),
        "rotation": float(value.get("rotation", 0.0)),
        "z_order": int(value.get("z_order", 0)),
        "opacity": float(value.get("opacity", 1.0)),
        "source_ref": value.get("source_ref"),
        "confidence": value.get("confidence"),
        "fallback_mode": FallbackMode(value.get("fallback_mode", "none")),
    }
    if kind is ElementKind.TEXT:
        return TextElement(
            **base,
            lines=[TextLine.from_dict(line) for line in value.get("lines", [])],
            text_opacity=float(value.get("text_opacity", 1.0)),
            alignment=value.get("alignment"),
            line_spacing_pt=value.get("line_spacing_pt"),
            role=str(value.get("role", "text")),
        )
    if kind is ElementKind.IMAGE:
        image_data = value.get("image_data")
        alpha_mask = value.get("alpha_mask")
        return ImageElement(
            **base,
            image_data=base64.b64decode(image_data) if image_data else None,
            source_xref=value.get("source_xref"),
            transform=(
                tuple(float(item) for item in value["transform"])
                if value.get("transform")
                else None
            ),
            crop=Rect.from_dict(value["crop"]) if value.get("crop") else None,
            alpha_mask=base64.b64decode(alpha_mask) if alpha_mask else None,
            image_opacity=float(value.get("image_opacity", 1.0)),
        )
    if kind is ElementKind.SHAPE:
        return ShapeElement(
            **base,
            shape_type=str(value.get("shape_type", "path")),
            path=list(value.get("path", [])),
            fill_color=(
                Color.from_dict(value["fill_color"]) if value.get("fill_color") else None
            ),
            fill_opacity=float(value.get("fill_opacity", 1.0)),
            stroke_color=(
                Color.from_dict(value["stroke_color"])
                if value.get("stroke_color")
                else None
            ),
            stroke_opacity=float(value.get("stroke_opacity", 1.0)),
            stroke_width_pt=float(value.get("stroke_width_pt", 0.0)),
            dash_style=value.get("dash_style"),
        )
    if kind is ElementKind.TABLE:
        return TableElement(
            **base,
            rows=int(value["rows"]),
            columns=int(value["columns"]),
            cells=list(value.get("cells", [])),
            borders=list(value.get("borders", [])),
            cell_backgrounds=list(value.get("cell_backgrounds", [])),
        )
    if kind is ElementKind.RASTER:
        return RasterElement(
            **base,
            image_data=base64.b64decode(value["image_data"]),
            reason=str(value["reason"]),
            source_elements=list(value.get("source_elements", [])),
        )
    raise ValueError(f"unsupported element kind: {kind}")


@dataclass
class PageModel:
    index: int
    width_pt: float
    height_pt: float
    rotation: int = 0
    crop_box: Rect | None = None
    elements: list[Element] = field(default_factory=list)
    background: dict[str, Any] | None = None

    def __post_init__(self) -> None:
        if self.index < 1:
            raise ValueError("page index must be positive")
        self.width_pt = _finite(self.width_pt, "page width")
        self.height_pt = _finite(self.height_pt, "page height")
        if self.width_pt <= 0 or self.height_pt <= 0:
            raise ValueError("page dimensions must be positive")
        if self.rotation % 90 != 0:
            raise ValueError("page rotation must be a multiple of 90 degrees")

    def to_dict(self) -> dict[str, Any]:
        return {
            "index": self.index,
            "width_pt": self.width_pt,
            "height_pt": self.height_pt,
            "rotation": self.rotation,
            "crop_box": self.crop_box.to_dict() if self.crop_box else None,
            "elements": [element.to_dict() for element in self.elements],
            "background": self.background,
        }

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> PageModel:
        crop_box = value.get("crop_box")
        return cls(
            index=int(value["index"]),
            width_pt=float(value["width_pt"]),
            height_pt=float(value["height_pt"]),
            rotation=int(value.get("rotation", 0)),
            crop_box=Rect.from_dict(crop_box) if crop_box else None,
            elements=[
                element_from_dict(element) for element in value.get("elements", [])
            ],
            background=value.get("background"),
        )


@dataclass
class DocumentModel:
    source_path: str
    pages: list[PageModel] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        if not self.source_path:
            raise ValueError("source_path must not be empty")

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_path": self.source_path,
            "pages": [page.to_dict() for page in self.pages],
            "metadata": self.metadata,
        }

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> DocumentModel:
        return cls(
            source_path=str(value["source_path"]),
            pages=[PageModel.from_dict(page) for page in value.get("pages", [])],
            metadata=dict(value.get("metadata", {})),
        )
