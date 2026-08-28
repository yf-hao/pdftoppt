from pathlib import Path
import shutil
from zipfile import ZipFile

import aspose.slides_foss as slides
import fitz
from lxml import etree
import pytest

from pdftoppt.pdf_model import page_to_model
from pdftoppt.fallback import materialize_fallbacks
from pdftoppt.model import (
    Color,
    DocumentModel,
    ImageElement,
    Rect,
    ShapeElement,
    TableElement,
    PageModel,
    TextElement,
    TextLine,
    TextRun,
)
from pdftoppt.pptx_render import (
    _line_segments,
    _rounded_rect_adjustment,
    _split_arrow_runs,
    render_document,
    render_page,
)
from pdftoppt.table_ocr import recover_page_tables


PDF_PATH = Path("第4章.pdf")


def test_render_page_40_creates_reopenable_pptx_with_editable_text(tmp_path: Path) -> None:
    output = tmp_path / "page-40.pptx"
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 40)
    render_page(model, output)

    with slides.Presentation(str(output)) as presentation:
        slide = presentation.slides[0]
        assert slide.shapes.length == 60
        text_values = []
        for shape in slide.shapes:
            text_frame = getattr(shape, "text_frame", None)
            if text_frame is not None and text_frame.text:
                text_values.append(text_frame.text)
        assert any("class Pet" in value for value in text_values)
        assert any("private final String id;" in value for value in text_values)

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/presentation.xml"))
    namespace = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
    slide_size = root.find("p:sldSz", namespace)
    assert slide_size is not None
    assert abs(int(slide_size.get("cx")) / 12_700 - model.width_pt) <= 0.5
    assert abs(int(slide_size.get("cy")) / 12_700 - model.height_pt) <= 0.5


def test_render_uses_arial_for_ordinary_latin_text_but_not_code(
    tmp_path: Path,
) -> None:
    ordinary = TextElement(
        id="ordinary-text",
        bbox=Rect(20, 20, 220, 40),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 220, 40),
                runs=[
                    TextRun(
                        "1991 年，Sun Microsystems",
                        font_family="InriaSerif-Regular",
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    code = TextElement(
        id="code-text",
        bbox=Rect(20, 60, 220, 80),
        role="code",
        lines=[
            TextLine(
                bbox=Rect(20, 60, 220, 80),
                runs=[
                    TextRun(
                        "public class Pet",
                        font_family="DejaVuSansMono",
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "font-fallbacks.pptx"
    render_page(
        PageModel(
            index=1,
            width_pt=300,
            height_pt=200,
            elements=[ordinary, code],
        ),
        output,
    )

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }

    def latin_font(shape_name: str) -> str:
        fonts = root.xpath(
            f'.//p:cNvPr[@name="{shape_name}"]/../../p:txBody//a:latin/@typeface',
            namespaces=namespace,
        )
        assert fonts
        return fonts[0]

    assert latin_font("ordinary-text") == "Arial"
    assert latin_font("code-text") == "Courier New"


def test_render_multiline_text_as_one_bounded_text_box(tmp_path: Path) -> None:
    element = TextElement(
        id="multiline-text",
        bbox=Rect(20, 20, 299, 62),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 299, 36),
                runs=[
                    TextRun(
                        "1991 年，Sun Microsystems",
                        bbox=Rect(20, 20, 299, 36),
                        font_size_pt=14,
                    )
                ],
            ),
            TextLine(
                bbox=Rect(20, 38, 180, 54),
                runs=[
                    TextRun(
                        "所在行的后续说明",
                        bbox=Rect(20, 38, 180, 54),
                        font_size_pt=14,
                    )
                ],
            ),
        ],
    )
    output = tmp_path / "multiline-text.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with slides.Presentation(str(output)) as presentation:
        text_shapes = [
            shape
            for shape in presentation.slides[0].shapes
            if getattr(shape, "text_frame", None) is not None
            and shape.text_frame.text
        ]
        assert len(text_shapes) == 1
        text = text_shapes[0].text_frame.text
        assert "1991 年，Sun Microsystems" in text
        assert "所在行的后续说明" in text
        assert text_shapes[0].x + text_shapes[0].width <= 300.01


def test_render_adjacent_text_blocks_merge_only_as_continuation(
    tmp_path: Path,
) -> None:
    first = TextElement(
        id="first-line",
        bbox=Rect(20, 20, 280, 36),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 280, 36),
                runs=[
                    TextRun(
                        "1991 年，Sun Microsystems，",
                        bbox=Rect(20, 20, 280, 36),
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    second = TextElement(
        id="second-line",
        bbox=Rect(20, 38, 180, 54),
        lines=[
            TextLine(
                bbox=Rect(20, 38, 180, 54),
                runs=[
                    TextRun(
                        "所在行的后续说明",
                        bbox=Rect(20, 38, 180, 54),
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "adjacent-text-blocks.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[first, second]),
        output,
    )

    with slides.Presentation(str(output)) as presentation:
        text_shapes = [
            shape
            for shape in presentation.slides[0].shapes
            if getattr(shape, "text_frame", None) is not None
            and shape.text_frame.text
        ]
        assert len(text_shapes) == 1
        assert "1991 年，Sun Microsystems，" in text_shapes[0].text_frame.text
        assert "所在行的后续说明" in text_shapes[0].text_frame.text


def test_render_keeps_completed_parenthetical_line_separate(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="oak-text",
        bbox=Rect(20, 20, 280, 62),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 210, 36),
                runs=[
                    TextRun(
                        "语言最初命名为 “Oak”（橡树）",
                        bbox=Rect(20, 20, 210, 36),
                        font_size_pt=14,
                    )
                ],
            ),
            TextLine(
                bbox=Rect(20, 38, 280, 54),
                runs=[
                    TextRun(
                        "后来才正式改名为 Java",
                        bbox=Rect(20, 38, 280, 54),
                        font_size_pt=14,
                    )
                ],
            ),
        ],
    )
    output = tmp_path / "oak-text.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with slides.Presentation(str(output)) as presentation:
        text_shapes = [
            shape
            for shape in presentation.slides[0].shapes
            if getattr(shape, "text_frame", None) is not None
            and shape.text_frame.text
        ]
        assert len(text_shapes) == 2
        assert any(
            shape.text_frame.text == "语言最初命名为 “Oak”（橡树）"
            for shape in text_shapes
        )


def test_render_directional_glyph_preserves_source_width(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="arrow-text",
        bbox=Rect(20, 20, 140, 45),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 140, 45),
                runs=[
                    TextRun("安全问题", bbox=Rect(20, 20, 100, 45), font_size_pt=20),
                    TextRun("→", bbox=Rect(100, 20, 110, 45), font_size_pt=20),
                ],
            )
        ],
    )
    output = tmp_path / "arrow-connector.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    connectors = root.xpath(".//p:cxnSp", namespaces=namespace)
    assert len(connectors) == 1
    connector = connectors[0]
    assert connector.xpath("./p:nvCxnSpPr/p:cNvPr/@name", namespaces=namespace) == [
        "arrow-text-segment-1"
    ]
    assert connector.xpath(".//a:tailEnd/@type", namespaces=namespace) == ["triangle"]
    assert not root.xpath('.//a:t[text()="→"]', namespaces=namespace)
    ext = connector.find("./p:spPr/a:xfrm/a:ext", namespace)
    assert ext is not None
    assert int(ext.get("cx", "0")) / 12_700 == pytest.approx(10, abs=0.01)


def test_render_directional_glyph_without_bbox_uses_line_fallback(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="arrow-without-bbox",
        bbox=Rect(20, 20, 140, 45),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 140, 45),
                runs=[TextRun("→", font_size_pt=20)],
            )
        ],
    )
    output = tmp_path / "arrow-without-bbox.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with slides.Presentation(str(output)) as presentation:
        connectors = [
            shape
            for shape in presentation.slides[0].shapes
            if type(shape).__name__ == "Connector"
        ]
    assert len(connectors) == 1


def test_render_compact_pointer_glyph_fills_gap_between_text_runs(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="compact-pointer",
        bbox=Rect(20, 20, 300, 50),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 300, 50),
                runs=[
                    TextRun("跨平台需求", bbox=Rect(20, 20, 100, 50), font_size_pt=30),
                    TextRun("►", bbox=Rect(100, 20, 110, 50), font_size_pt=30),
                    TextRun("一次编写，到处运行", bbox=Rect(220, 20, 300, 50), font_size_pt=30),
                ],
            )
        ],
    )
    output = tmp_path / "compact-pointer.pptx"
    render_page(
        PageModel(index=1, width_pt=400, height_pt=200, elements=[element]),
        output,
    )

    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    connectors = root.xpath(".//p:cxnSp", namespaces=namespace)
    assert len(connectors) == 1
    connector = connectors[0]
    off = connector.find("./p:spPr/a:xfrm/a:off", namespace)
    ext = connector.find("./p:spPr/a:xfrm/a:ext", namespace)
    assert off is not None
    assert ext is not None
    assert int(off.get("x", "0")) / 12_700 == pytest.approx(119.5, abs=0.01)
    assert int(ext.get("cx", "0")) / 12_700 == pytest.approx(81.0, abs=0.01)
    assert connector.xpath(".//a:tailEnd/@type", namespaces=namespace) == ["triangle"]
    assert not root.xpath('.//a:t[text()="►"]', namespaces=namespace)


def test_split_directional_glyph_uses_character_bbox() -> None:
    char_boxes = tuple(
        Rect(start, 20, start + 10, 40)
        for start in (20, 30, 40, 50)
    )
    parts = _split_arrow_runs(
        TextRun(
            "跨平台→",
            bbox=Rect(20, 20, 70, 40),
            char_bboxes=char_boxes,
            font_size_pt=20,
        )
    )

    assert [part.text for part in parts] == ["跨平台", "→"]
    assert parts[0].bbox == Rect(20, 20, 50, 40)
    assert parts[1].bbox == Rect(50, 20, 60, 40)
    assert parts[1].char_bboxes == (char_boxes[-1],)


def test_render_splits_directional_glyph_from_mixed_text_run(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="mixed-arrow",
        bbox=Rect(20, 20, 140, 45),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 140, 45),
                runs=[
                    TextRun(
                        "跨平台需求→",
                        bbox=Rect(20, 20, 110, 45),
                        font_size_pt=20,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "mixed-arrow.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with slides.Presentation(str(output)) as presentation:
        shapes = presentation.slides[0].shapes
        assert any(shape.text_frame.text == "跨平台需求" for shape in shapes)
        assert sum(type(shape).__name__ == "Connector" for shape in shapes) == 1

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    assert not root.xpath('.//a:t[text()="→"]', namespaces=namespace)


def test_render_page_40_arrows_use_source_character_extents(
    tmp_path: Path,
) -> None:
    output = tmp_path / "page-40-arrows.pptx"
    with fitz.open(PDF_PATH) as document:
        render_page(page_to_model(document, 40), output)

    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    extents = []
    for connector in root.xpath(".//p:cxnSp", namespaces=namespace):
        off = connector.find("./p:spPr/a:xfrm/a:off", namespace)
        ext = connector.find("./p:spPr/a:xfrm/a:ext", namespace)
        assert off is not None
        assert ext is not None
        extents.append(
            (
                int(off.get("x", "0")) / 12_700,
                int(off.get("y", "0")) / 12_700,
                int(ext.get("cx", "0")) / 12_700,
                int(ext.get("cy", "0")) / 12_700,
            )
        )

    expected_extents = sorted(
        [
            (355.0, 103.129, 36.025, 0.01),
            (355.0, 153.129, 36.025, 0.01),
        ]
    )
    assert len(extents) == len(expected_extents)
    for actual, expected in zip(sorted(extents), expected_extents):
        assert actual == pytest.approx(expected, abs=0.01)


def test_render_vector_line_preserves_path_endpoints(tmp_path: Path) -> None:
    element = ShapeElement(
        id="path-line",
        bbox=Rect(10, 10, 110, 30),
        shape_type="line",
        path=[
            {
                "op": "l",
                "start": [20, 20],
                "end": [100, 20],
            }
        ],
        stroke_color=Color(0, 0, 0),
        stroke_width_pt=1,
    )
    output = tmp_path / "path-line.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    connector = root.xpath(".//p:cxnSp", namespaces=namespace)[0]
    off = connector.find("./p:spPr/a:xfrm/a:off", namespace)
    ext = connector.find("./p:spPr/a:xfrm/a:ext", namespace)
    assert off is not None
    assert ext is not None
    assert int(off.get("x", "0")) / 12_700 == pytest.approx(20, abs=0.01)
    assert int(off.get("y", "0")) / 12_700 == pytest.approx(20, abs=0.01)
    assert int(ext.get("cx", "0")) / 12_700 == pytest.approx(80, abs=0.01)
    assert int(ext.get("cy", "0")) / 12_700 == pytest.approx(0.01, abs=0.01)


def test_line_segments_add_space_after_pdf_list_markers() -> None:
    line = TextLine(
        bbox=Rect(0, 0, 100, 20),
        runs=[
            TextRun("▪", bbox=Rect(0, 0, 10, 20)),
            TextRun("成员变量", bbox=Rect(20, 0, 80, 20)),
        ],
    )

    segments = _line_segments(line)

    assert [run.text for run in segments[0][4]] == ["▪ ", "成员变量"]


def test_line_segments_normalize_markers_without_run_bboxes() -> None:
    line = TextLine(
        bbox=Rect(0, 0, 100, 20),
        runs=[TextRun("▪"), TextRun("成员变量")],
    )

    segments = _line_segments(line)

    assert [run.text for run in segments[0][4]] == ["▪ ", "成员变量"]


@pytest.mark.parametrize(
    ("runs", "expected"),
    [
        ([TextRun("▪成员", bbox=Rect(0, 0, 40, 20))], ["▪ 成员"]),
        ([TextRun("▪", bbox=Rect(0, 0, 10, 20))], ["▪ "]),
        (
            [
                TextRun("▪ ", bbox=Rect(0, 0, 10, 20)),
                TextRun("成员", bbox=Rect(20, 0, 40, 20)),
            ],
            ["▪ ", "成员"],
        ),
    ],
)
def test_line_segments_keep_list_marker_spacing(
    runs: list[TextRun],
    expected: list[str],
) -> None:
    line = TextLine(bbox=Rect(0, 0, 100, 20), runs=runs)

    segments = _line_segments(line)

    assert [run.text for run in segments[0][4]] == expected


def test_render_page_7_writes_shape_alpha_and_keeps_fallbacks(tmp_path: Path) -> None:
    output = tmp_path / "page-7.pptx"
    with fitz.open(PDF_PATH) as document:
        page = document[6]
        model = materialize_fallbacks(page, page_to_model(document, 7), scale=1.0)
        transparent_shapes = [
            element
            for element in model.elements
            if isinstance(element, ShapeElement)
            and element.fill_color is not None
            and 0 < element.fill_opacity < 1
        ]
    assert transparent_shapes
    render_page(model, output)

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    alpha_values = [
        int(value) for value in root.xpath('.//*[local-name()="alpha"]/@val')
    ]
    assert alpha_values
    assert any(value < 100_000 for value in alpha_values)
    assert all(0 <= value <= 100_000 for value in alpha_values)


@pytest.mark.skipif(
    shutil.which("tesseract") is None
    or not Path("artifacts/tessdata/chi_sim.traineddata").is_file(),
    reason="local Tesseract chi_sim data is not installed",
)
def test_render_page_105_uses_native_editable_table(
    tmp_path: Path,
) -> None:
    output = tmp_path / "page-105.pptx"
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 105)
    recovered, report = recover_page_tables(
        model,
        tessdata_dir=Path("artifacts/tessdata"),
        minimum_confidence=0.5,
    )
    assert report[0]["status"] == "replaced"
    render_page(recovered, output)

    with slides.Presentation(str(output)) as presentation:
        tables = [
            shape
            for shape in presentation.slides[0].shapes
            if type(shape).__name__ == "Table"
        ]
        assert len(tables) == 1
        table = tables[0]
        text = table.rows[1].as_i_cell_collection[0].text_frame.text
        assert text == "animal.type"
        assert all(
            portion.portion_format.font_bold != slides.NullableBool.TRUE
            for row in table.rows
            for cell in row.as_i_cell_collection
            for paragraph in cell.text_frame.paragraphs
            for portion in paragraph.portions
        )


def test_render_page_78_only_keeps_title_text_bold(tmp_path: Path) -> None:
    output = tmp_path / "page-78.pptx"
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 78)
    render_page(model, output)

    with slides.Presentation(str(output)) as presentation:
        bold_texts = []
        non_title_bold = []
        title_shapes = ("text-0", "text-10", "text-12")
        for shape in presentation.slides[0].shapes:
            text_frame = getattr(shape, "text_frame", None)
            if text_frame is None:
                continue
            for paragraph in text_frame.paragraphs:
                for portion in paragraph.portions:
                    if portion.portion_format.font_bold == slides.NullableBool.TRUE:
                        bold_texts.append((shape.name, portion.text))
                        if not any(title in shape.name for title in title_shapes):
                            non_title_bold.append((shape.name, portion.text))
        assert bold_texts
        assert not non_title_bold


def test_render_page_114_splits_grouped_arrows_from_annotation_text(
    tmp_path: Path,
) -> None:
    output = tmp_path / "page-114.pptx"
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 114)
    render_page(model, output)

    with slides.Presentation(str(output)) as presentation:
        shapes = {
            shape.name: shape
            for shape in presentation.slides[0].shapes
            if "page-114-text-" in shape.name
        }
        for text_id, expected in (
            ("page-114-text-16-segment-1", "抽象方法没有方法体"),
            ("page-114-text-17-segment-1", "可以有成员变量"),
        ):
            shape = shapes[text_id]
            assert shape.text_frame.text == expected
            assert shape.height < 30


def test_render_page_119_preserves_small_rounded_corners(
    tmp_path: Path,
) -> None:
    output = tmp_path / "page-119.pptx"
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 119)
        rounded = {
            element.id: element
            for element in model.elements
            if isinstance(element, ShapeElement)
            and element.shape_type == "rounded_rectangle"
        }
    assert _rounded_rect_adjustment(rounded["page-119-drawing-12"]) == 1150
    render_page(model, output)

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    rounded_shape = root.xpath(
        './/p:cNvPr[@name="page-119-drawing-12"]/../..',
        namespaces=namespace,
    )[0]
    geometry = rounded_shape.find("./p:spPr/a:prstGeom", namespace)
    assert geometry is not None
    assert geometry.get("prst") == "roundRect"
    guide = geometry.find("./a:avLst/a:gd[@name='adj']", namespace)
    assert guide is not None
    assert guide.get("fmla") == "val 1150"


def test_render_document_applies_rounded_corner_adjustments(
    tmp_path: Path,
) -> None:
    output = tmp_path / "document-119.pptx"
    with fitz.open(PDF_PATH) as document:
        page = page_to_model(document, 119)
    render_document(DocumentModel(source_path=str(PDF_PATH), pages=[page]), output)

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    guides = root.xpath(
        './/p:cNvPr[contains(@name, "page-119-drawing-")]/../..'
        '/p:spPr/a:prstGeom/a:avLst/a:gd[@name="adj"]/@fmla',
        namespaces=namespace,
    )
    assert "val 1150" in guides


def test_pages_130_and_131_render_content_as_picture_frames(
    tmp_path: Path,
) -> None:
    for page_number in (130, 131):
        output = tmp_path / f"page-{page_number}.pptx"
        with fitz.open(PDF_PATH) as document:
            model = page_to_model(document, page_number)
            recovered, report = recover_page_tables(
                model,
                tessdata_dir=Path("artifacts/tessdata"),
            )
        render_page(recovered, output)

        assert report[0]["classification"] == "page_content_image"
        assert any(
            isinstance(element, ImageElement)
            and element.id.startswith(f"page-{page_number}-image-")
            for element in recovered.elements
        )
        assert not any(isinstance(element, TableElement) for element in recovered.elements)
        with slides.Presentation(str(output)) as presentation:
            picture_names = {
                shape.name
                for shape in presentation.slides[0].shapes
                if type(shape).__name__ == "PictureFrame"
            }
        assert any(name.startswith(f"page-{page_number}-image-") for name in picture_names)


def test_render_cover_only_keeps_cover_titles_bold(tmp_path: Path) -> None:
    output = tmp_path / "cover.pptx"
    with fitz.open(PDF_PATH) as document:
        model = page_to_model(document, 1)
    render_page(model, output)

    with slides.Presentation(str(output)) as presentation:
        bold_shapes = {
            shape.name
            for shape in presentation.slides[0].shapes
            if getattr(shape, "text_frame", None) is not None
            and any(
                portion.portion_format.font_bold == slides.NullableBool.TRUE
                for paragraph in shape.text_frame.paragraphs
                for portion in paragraph.portions
            )
        }
    assert bold_shapes == {"page-1-text-2", "page-1-text-3"}
