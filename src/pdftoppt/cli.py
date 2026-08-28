"""Convenient command-line entry point for PDF to PPTX conversion."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from .convert import _print_progress, convert_pdf


def default_output_path(input_path: Path) -> Path:
    """Return the default PPTX path next to the input PDF."""
    return input_path.with_suffix(".pptx")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pdftoppt",
        description="Convert a PDF to an editable PPTX.",
    )
    parser.add_argument("input", type=Path, help="source PDF")
    parser.add_argument(
        "output",
        type=Path,
        nargs="?",
        help="output PPTX; defaults to the input filename with a .pptx suffix",
    )
    parser.add_argument(
        "-o",
        "--output",
        dest="output_option",
        type=Path,
        help="output PPTX; alternative to the optional positional output",
    )
    parser.add_argument(
        "--pages",
        help="one-based pages and ranges, for example 1,7,40-41",
    )
    parser.add_argument("--tessdata-dir", type=Path)
    parser.add_argument("--minimum-confidence", type=float, default=0.75)
    parser.add_argument("--fallback-scale", type=float, default=2.0)
    parser.add_argument("--report", type=Path)
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)
    if args.output is not None and args.output_option is not None:
        parser.error("output positional argument and --output are mutually exclusive")
    output = args.output_option or args.output or default_output_path(args.input)
    try:
        result = convert_pdf(
            args.input,
            output,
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
