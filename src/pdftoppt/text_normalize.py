"""Normalize extracted text before it reaches the document model or renderer."""

from __future__ import annotations

from dataclasses import replace
from typing import Iterable

from .model import TextRun


LIST_MARKERS = frozenset("▪•◦●○◆◇‣⁃")


def normalize_list_marker_spacing(runs: Iterable[TextRun]) -> list[TextRun]:
    """Ensure a list marker has a visible space before its list text."""
    normalized = list(runs)
    for index, run in enumerate(normalized):
        leading_length = len(run.text) - len(run.text.lstrip())
        content = run.text[leading_length:]
        if not content or content[0] not in LIST_MARKERS:
            continue

        if len(content) > 1:
            if not content[1].isspace():
                marker_end = leading_length + 1
                normalized[index] = replace(
                    run,
                    text=f"{run.text[:marker_end]} {run.text[marker_end:]}",
                )
        else:
            next_text = (
                normalized[index + 1].text
                if index + 1 < len(normalized)
                else ""
            )
            if not next_text or not next_text[0].isspace():
                normalized[index] = replace(run, text=f"{run.text} ")
        break
    return normalized
