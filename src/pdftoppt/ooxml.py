"""Small OOXML extensions needed by the PPTX renderer."""

from __future__ import annotations

import os
import tempfile
import zipfile
from pathlib import Path
from typing import Callable, Mapping

from lxml import etree

from .model import pt_to_emu


_PRESENTATION_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_SLIDE_SIZE_TAG = f"{{{_PRESENTATION_NS}}}sldSz"
_ALPHA_TAG = f"{{{_DRAWING_NS}}}alpha"
_SOLID_FILL_TAG = f"{{{_DRAWING_NS}}}solidFill"
_SRGB_COLOR_TAG = f"{{{_DRAWING_NS}}}srgbClr"
_LINE_TAG = f"{{{_DRAWING_NS}}}ln"
_TEXT_BODY_TAG = f"{{{_PRESENTATION_NS}}}txBody"
_SP_TAG = f"{{{_PRESENTATION_NS}}}sp"
_SP_PR_TAG = f"{{{_PRESENTATION_NS}}}spPr"
_XFRM_TAG = f"{{{_DRAWING_NS}}}xfrm"
_PRST_GEOM_TAG = f"{{{_DRAWING_NS}}}prstGeom"
_AV_LST_TAG = f"{{{_DRAWING_NS}}}avLst"
_GD_TAG = f"{{{_DRAWING_NS}}}gd"
_TEXT_TAG = f"{{{_DRAWING_NS}}}t"
_XML_SPACE_ATTR = "{http://www.w3.org/XML/1998/namespace}space"
_FONT_TYPEFACE_REPLACEMENTS = {
    "Aptos Display": "Arial",
    "Aptos": "Arial",
    "NewCMMath-Book": "Cambria Math",
    "DejaVuSansMono-Oblique": "Courier New",
}


def _rewrite_package(
    path: Path,
    transform: Callable[[str, bytes], bytes],
) -> None:
    path = path.resolve()
    if not path.is_file():
        raise FileNotFoundError(path)

    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            dir=path.parent,
            prefix=f".{path.name}.",
            suffix=".tmp",
            delete=False,
        ) as temporary:
            temporary_path = Path(temporary.name)
        with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(
            temporary_path, "w", compression=zipfile.ZIP_DEFLATED
        ) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                data = transform(item.filename, data)
                target.writestr(item, data)
        os.replace(temporary_path, path)
        temporary_path = None
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def set_slide_size(path: Path, width_pt: float, height_pt: float) -> None:
    """Set presentation-wide slide dimensions in an existing PPTX."""

    def transform(filename: str, data: bytes) -> bytes:
        if filename != "ppt/presentation.xml":
            return data
        root = etree.fromstring(data)
        slide_size = root.find(_SLIDE_SIZE_TAG)
        if slide_size is None:
            slide_size = etree.Element(_SLIDE_SIZE_TAG)
            root.insert(0, slide_size)
        slide_size.set("cx", str(pt_to_emu(width_pt)))
        slide_size.set("cy", str(pt_to_emu(height_pt)))
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    _rewrite_package(path, transform)


def normalize_font_typefaces(path: Path) -> None:
    """Replace unsupported font names in all presentation XML parts."""

    def transform(filename: str, data: bytes) -> bytes:
        if not filename.startswith("ppt/") or not filename.endswith(".xml"):
            return data
        root = etree.fromstring(data)
        changed = False
        for node in root.iter():
            typeface = node.get("typeface")
            replacement = _FONT_TYPEFACE_REPLACEMENTS.get(typeface)
            if replacement is None:
                continue
            node.set("typeface", replacement)
            changed = True
        if not changed:
            return data
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    _rewrite_package(path, transform)


def preserve_text_whitespace(path: Path) -> None:
    """Mark leading or trailing whitespace in DrawingML text as significant."""

    def transform(filename: str, data: bytes) -> bytes:
        if not filename.startswith("ppt/") or not filename.endswith(".xml"):
            return data
        root = etree.fromstring(data)
        changed = False
        for node in root.iter(_TEXT_TAG):
            text = node.text or ""
            if text and (text[0].isspace() or text[-1].isspace()):
                if node.get(_XML_SPACE_ATTR) != "preserve":
                    node.set(_XML_SPACE_ATTR, "preserve")
                    changed = True
        if not changed:
            return data
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    _rewrite_package(path, transform)


def _set_color_alpha(color: etree._Element, opacity: float) -> None:
    alpha = color.find(_ALPHA_TAG)
    if alpha is None:
        alpha = etree.SubElement(color, _ALPHA_TAG)
    alpha.set("val", str(round(max(0.0, min(1.0, opacity)) * 100_000)))


def _set_solid_fill_alpha(parent: etree._Element, opacity: float) -> None:
    solid_fill = parent.find(_SOLID_FILL_TAG)
    if solid_fill is None:
        return
    color = solid_fill.find(_SRGB_COLOR_TAG)
    if color is not None:
        _set_color_alpha(color, opacity)


def apply_shape_alpha(
    path: Path,
    alpha_specs: Mapping[str, Mapping[str, float]],
) -> None:
    """Write fill, line, and text alpha values for named PPTX shapes."""

    def transform(filename: str, data: bytes) -> bytes:
        if not filename.startswith("ppt/slides/slide") or not filename.endswith(".xml"):
            return data
        root = etree.fromstring(data)
        for name_node in root.iter(f"{{{_PRESENTATION_NS}}}cNvPr"):
            name = name_node.get("name")
            spec = alpha_specs.get(name)
            if spec is None:
                continue
            shape = name_node.getparent().getparent()
            shape_properties = shape.find(f"{{{_PRESENTATION_NS}}}spPr")
            if shape_properties is not None:
                if "fill" in spec:
                    _set_solid_fill_alpha(shape_properties, spec["fill"])
                if "stroke" in spec:
                    line = shape_properties.find(_LINE_TAG)
                    if line is not None:
                        _set_solid_fill_alpha(line, spec["stroke"])
            if "text" in spec:
                text_body = shape.find(_TEXT_BODY_TAG)
                if text_body is not None:
                    for descendant in text_body.iter(_SOLID_FILL_TAG):
                        color = descendant.find(_SRGB_COLOR_TAG)
                        if color is not None:
                            _set_color_alpha(color, spec["text"])
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    _rewrite_package(path, transform)


def apply_round_rect_adjustments(
    path: Path,
    adjustments: Mapping[str, int],
) -> None:
    """Set the OOXML adjustment for named rounded-rectangle shapes."""

    def transform(filename: str, data: bytes) -> bytes:
        if not filename.startswith("ppt/slides/slide") or not filename.endswith(".xml"):
            return data
        root = etree.fromstring(data)
        for name_node in root.iter(f"{{{_PRESENTATION_NS}}}cNvPr"):
            adjustment = adjustments.get(name_node.get("name", ""))
            if adjustment is None:
                continue
            shape = name_node.getparent().getparent()
            if shape.tag != _SP_TAG:
                continue
            shape_properties = shape.find(_SP_PR_TAG)
            if shape_properties is None:
                continue
            geometry = shape_properties.find(_PRST_GEOM_TAG)
            if geometry is None:
                geometry = shape_properties.find(f"{{{_DRAWING_NS}}}custGeom")
            if geometry is not None:
                shape_properties.remove(geometry)
            geometry = etree.Element(_PRST_GEOM_TAG, prst="roundRect")
            av_list = etree.SubElement(geometry, _AV_LST_TAG)
            guide = etree.SubElement(av_list, _GD_TAG)
            guide.set("name", "adj")
            guide.set("fmla", f"val {max(1, min(50_000, adjustment))}")
            xfrm = shape_properties.find(_XFRM_TAG)
            insert_at = (
                list(shape_properties).index(xfrm) + 1
                if xfrm is not None
                else 0
            )
            shape_properties.insert(insert_at, geometry)
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    _rewrite_package(path, transform)
