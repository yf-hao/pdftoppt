from pathlib import Path
from zipfile import ZipFile

import aspose.slides_foss as slides
import json

from pdftoppt.convert import convert_pdf, parse_page_spec


PDF_PATH = Path("第4章.pdf")


def test_parse_page_spec_deduplicates_and_sorts_pages() -> None:
    assert parse_page_spec("7,1,40-41,40", 142) == [1, 7, 40, 41]


def test_convert_selected_pages_writes_reopenable_pptx_and_report(tmp_path: Path) -> None:
    output = tmp_path / "sample.pptx"
    progress: list[str] = []
    result = convert_pdf(
        PDF_PATH,
        output,
        page_spec="1,40",
        progress_callback=progress.append,
    )

    assert result.success
    assert progress == [
        "processing page 1/2 (PDF page 1)",
        "checking table OCR for page 1/2",
        "checking image fallbacks for page 1/2",
        "processing page 2/2 (PDF page 40)",
        "checking table OCR for page 2/2",
        "checking image fallbacks for page 2/2",
        "rendering 2 pages to PPTX",
    ]
    assert result.output_path == output.resolve()
    assert result.report_path.is_file()
    assert result.report["status"] == "ok"
    assert result.report["converted_page_count"] == 2
    assert [item["page"] for item in result.report["pages"]] == [1, 40]
    with ZipFile(output) as archive:
        assert archive.testzip() is None
    with slides.Presentation(str(output)) as presentation:
        assert presentation.slides.length == 2

    saved_report = json.loads(result.report_path.read_text(encoding="utf-8"))
    assert saved_report["status"] == "ok"
