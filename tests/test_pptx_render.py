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
    DocumentModel,
    ImageElement,
    PageModel,
    Rect,
    ShapeElement,
    TableElement,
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


def test_render_maps_pdf_cjk_font_to_microsoft_yahei(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="cjk-font",
        bbox=Rect(20, 20, 280, 45),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 280, 45),
                runs=[
                    TextRun(
                        "语言最初命名为 Oak",
                        bbox=Rect(20, 20, 280, 45),
                        font_family="SIL-Hei-Med-Jian",
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "cjk-font.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml")
        root = etree.fromstring(slide_xml)
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    fonts = root.xpath(
        './/p:cNvPr[@name="cjk-font"]/../../p:txBody//a:*[self::a:latin or self::a:ea]',
        namespaces=namespace,
    )
    assert [font.get("typeface") for font in fonts] == [
        "Arial",
        "Microsoft YaHei",
    ]
    assert b"SIL-Hei-Med-Jian" not in slide_xml


def test_render_does_not_apply_cjk_mapping_to_code_font(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="code-font",
        bbox=Rect(20, 20, 280, 45),
        role="code",
        lines=[
            TextLine(
                bbox=Rect(20, 20, 280, 45),
                runs=[
                    TextRun(
                        "public class Pet",
                        bbox=Rect(20, 20, 280, 45),
                        font_family="DejaVuSansMono",
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "code-font.pptx"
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
    fonts = root.xpath(
        './/p:cNvPr[@name="code-font"]/../../p:txBody//a:*[self::a:latin or self::a:ea]',
        namespaces=namespace,
    )
    assert [font.get("typeface") for font in fonts] == [
        "Courier New",
        "Courier New",
    ]


def test_render_maps_oblique_code_font_to_courier_new(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="oblique-code-font",
        bbox=Rect(20, 20, 280, 45),
        role="code",
        lines=[
            TextLine(
                bbox=Rect(20, 20, 280, 45),
                runs=[
                    TextRun(
                        "// comment",
                        bbox=Rect(20, 20, 280, 45),
                        font_family="DejaVuSansMono-Oblique",
                        font_size_pt=14,
                        italic=True,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "oblique-code-font.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml")
        root = etree.fromstring(slide_xml)
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    fonts = root.xpath(
        './/p:cNvPr[@name="oblique-code-font"]/../../p:txBody//a:*'
        '[self::a:latin or self::a:ea]',
        namespaces=namespace,
    )
    assert [font.get("typeface") for font in fonts] == [
        "Courier New",
        "Courier New",
    ]
    assert b"DejaVuSansMono-Oblique" not in slide_xml
    assert root.xpath(
        './/p:cNvPr[@name="oblique-code-font"]/../../p:txBody//a:rPr/@i',
        namespaces=namespace,
    ) == ["1"]


def test_render_maps_math_font_to_cambria_math(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="math-font",
        bbox=Rect(20, 20, 280, 45),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 280, 45),
                runs=[
                    TextRun(
                        "𝚓𝚊𝚟𝚊𝚌",
                        bbox=Rect(20, 20, 280, 45),
                        font_family="NewCMMath-Book",
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "math-font.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml")
        root = etree.fromstring(slide_xml)
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    fonts = root.xpath(
        './/p:cNvPr[@name="math-font"]/../../p:txBody//a:*'
        '[self::a:latin or self::a:ea]',
        namespaces=namespace,
    )
    assert [font.get("typeface") for font in fonts] == [
        "Arial",
        "Cambria Math",
    ]
    assert b"NewCMMath-Book" not in slide_xml


def test_render_replaces_default_theme_fonts(tmp_path: Path) -> None:
    output = tmp_path / "theme-fonts.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[]),
        output,
    )

    with ZipFile(output) as archive:
        theme_xml = archive.read("ppt/theme/theme1.xml")
        root = etree.fromstring(theme_xml)
    namespace = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    assert b"Aptos" not in theme_xml
    assert root.xpath(
        "./a:themeElements/a:fontScheme/a:majorFont/a:latin/@typeface",
        namespaces=namespace,
    ) == ["Arial"]
    assert root.xpath(
        "./a:themeElements/a:fontScheme/a:minorFont/a:latin/@typeface",
        namespaces=namespace,
    ) == ["Arial"]


def test_render_preserves_leading_spaces_in_text_runs(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="indented-arrow",
        bbox=Rect(20, 20, 280, 45),
        role="code",
        lines=[
            TextLine(
                bbox=Rect(20, 20, 280, 45),
                runs=[
                    TextRun(
                        "        ↓",
                        bbox=Rect(20, 20, 110, 45),
                        font_family="DejaVuSansMono",
                        font_size_pt=14,
                    )
                ],
            )
        ],
    )
    output = tmp_path / "indented-arrow.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml")
        root = etree.fromstring(slide_xml)
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "xml": "http://www.w3.org/XML/1998/namespace",
    }
    text = root.xpath(
        './/p:cNvPr[@name="indented-arrow"]/../../p:txBody//a:t/text()',
        namespaces=namespace,
    )
    assert text == ["        ↓"]
    text_node = root.xpath(
        './/p:cNvPr[@name="indented-arrow"]/../../p:txBody//a:t[string()]',
        namespaces=namespace,
    )[0]
    assert text_node.get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"
    offset = root.xpath(
        './/p:cNvPr[@name="indented-arrow"]/../../p:spPr/a:xfrm/a:off',
        namespaces=namespace,
    )[0]
    assert int(offset.get("x")) / 12_700 == 20


def test_render_preserves_title_geometric_gap_without_inserting_space(
    tmp_path: Path,
) -> None:
    element = TextElement(
        id="title-gap",
        bbox=Rect(40, 20, 300, 50),
        role="title",
        lines=[
            TextLine(
                bbox=Rect(40, 20, 300, 50),
                runs=[
                    TextRun(
                        "第",
                        bbox=Rect(40, 20, 66, 50),
                        font_family="STHeitiSC-Medium",
                        font_size_pt=26,
                        bold=True,
                    ),
                    TextRun(
                        "2",
                        bbox=Rect(72.5, 20, 86.358, 50),
                        font_family="InriaSerif-Bold",
                        font_size_pt=26,
                        bold=True,
                    ),
                    TextRun(
                        " 章",
                        bbox=Rect(86.358, 20, 118.858, 50),
                        font_family="STHeitiSC-Medium",
                        font_size_pt=26,
                        bold=True,
                    ),
                ],
            )
        ],
    )
    output = tmp_path / "title-gap.pptx"
    render_page(
        PageModel(index=1, width_pt=400, height_pt=200, elements=[element]),
        output,
    )

    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    shapes = root.xpath(
        './/p:cNvPr[starts-with(@name, "title-gap")]/../..',
        namespaces=namespace,
    )
    texts = [
        "".join(shape.xpath(".//a:t/text()", namespaces=namespace))
        for shape in shapes
    ]
    assert texts == ["第", "2 章"]
    assert "".join(texts) == "第2 章"
    offsets = [
        float(shape.xpath("./p:spPr/a:xfrm/a:off/@x", namespaces=namespace)[0])
        / 12_700
        for shape in shapes
    ]
    assert offsets == [40, 72.5]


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


def test_render_long_arrow_as_editable_connector(tmp_path: Path) -> None:
    element = TextElement(
        id="long-arrow",
        bbox=Rect(20, 20, 220, 50),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 220, 50),
                runs=[
                    TextRun("起点", bbox=Rect(20, 20, 50, 50), font_size_pt=20),
                    TextRun("→", bbox=Rect(50, 20, 60, 50), font_size_pt=20),
                    TextRun("终点", bbox=Rect(190, 20, 220, 50), font_size_pt=20),
                ],
            )
        ],
    )
    output = tmp_path / "long-arrow.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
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
    assert connectors[0].xpath(".//a:tailEnd/@type", namespaces=namespace) == [
        "triangle"
    ]
    assert not root.xpath('.//a:t[text()="→"]', namespaces=namespace)


def test_render_short_arrow_keeps_original_text_glyph(tmp_path: Path) -> None:
    element = TextElement(
        id="short-arrow",
        bbox=Rect(20, 20, 100, 50),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 100, 50),
                runs=[
                    TextRun("起点", bbox=Rect(20, 20, 50, 50), font_size_pt=20),
                    TextRun("→", bbox=Rect(50, 20, 60, 50), font_size_pt=20),
                    TextRun("终点", bbox=Rect(80, 20, 100, 50), font_size_pt=20),
                ],
            )
        ],
    )
    output = tmp_path / "short-arrow.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    assert not root.xpath(".//p:cxnSp", namespaces=namespace)
    assert root.xpath('.//a:t[text()="→"]', namespaces=namespace)


def test_render_inline_arrows_as_text(tmp_path: Path) -> None:
    element = TextElement(
        id="inline-arrows",
        bbox=Rect(20, 20, 220, 100),
        lines=[
            TextLine(
                bbox=Rect(20, 20, 220, 50),
                runs=[
                    TextRun(
                        "javac Test.java → ",
                        bbox=Rect(20, 20, 170, 50),
                        font_size_pt=20,
                    ),
                    TextRun("需要 JDK", bbox=Rect(170, 20, 220, 50), font_size_pt=20),
                ],
            ),
            TextLine(
                bbox=Rect(20, 60, 180, 90),
                runs=[
                    TextRun(
                        "java Test → JRE",
                        bbox=Rect(20, 60, 180, 90),
                        font_size_pt=20,
                    )
                ],
            ),
        ],
    )
    output = tmp_path / "inline-arrows.pptx"
    render_page(
        PageModel(index=1, width_pt=300, height_pt=200, elements=[element]),
        output,
    )

    namespace = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    }
    with ZipFile(output) as archive:
        root = etree.fromstring(archive.read("ppt/slides/slide1.xml"))
    assert not root.xpath(".//p:cxnSp", namespaces=namespace)
    assert len(
        root.xpath(
            './/a:t[text()="→"] | .//a:t[contains(text(), "→")]',
            namespaces=namespace,
        )
    ) >= 2


def test_mixed_span_arrow_uses_complete_prefix_as_endpoint(tmp_path: Path) -> None:
    source = TextElement(
        id="source",
        bbox=Rect(100, 20, 243, 50),
        lines=[
            TextLine(
                bbox=Rect(100, 20, 243, 50),
                runs=[
                    TextRun("字节码", bbox=Rect(100, 20, 160, 50), font_size_pt=20),
                    TextRun("(.class) →", bbox=Rect(166, 20, 243, 50), font_size_pt=20),
                ],
            )
        ],
    )
    target = TextElement(
        id="target",
        bbox=Rect(320, 20, 440, 50),
        lines=[
            TextLine(
                bbox=Rect(320, 20, 440, 50),
                runs=[TextRun("不同平台运行", bbox=Rect(320, 20, 440, 50), font_size_pt=20)],
            )
        ],
    )
    output = tmp_path / "mixed-span-arrow.pptx"
    render_page(
        PageModel(index=1, width_pt=500, height_pt=200, elements=[source, target]),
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
    off = connectors[0].find("./p:spPr/a:xfrm/a:off", namespace)
    assert off is not None
    assert int(off.get("x", "0")) / 12_700 > 235
    assert not root.xpath('.//a:t[text()="→"]', namespaces=namespace)


def test_split_directional_glyph_uses_character_bboxes() -> None:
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
    assert bold_shapes == {
        "page-1-text-2",
        "page-1-text-3",
        "page-1-text-3-segment-1",
    }
