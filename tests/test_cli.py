import shutil
from pathlib import Path

from pdftoppt.cli import default_output_path, main


PDF_PATH = Path("第4章.pdf")


def test_default_output_path_uses_pdf_stem(tmp_path: Path) -> None:
    assert default_output_path(tmp_path / "lesson.pdf") == tmp_path / "lesson.pptx"


def test_cli_converts_to_default_output_path(tmp_path: Path, capsys) -> None:
    source = tmp_path / "lesson.pdf"
    shutil.copyfile(PDF_PATH, source)

    assert main([str(source), "--pages", "1"]) == 0

    output = source.with_suffix(".pptx")
    report = source.with_suffix(".report.json")
    assert output.is_file()
    assert report.is_file()
    assert str(output) in capsys.readouterr().out
