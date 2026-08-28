"""Shared text symbol definitions used during PDF extraction and rendering."""

from __future__ import annotations


ARROW_CHARS = frozenset(
    "←↑→↓↔↕↖↗↘↙"
    "⟵⟶⟷⟸⟹"
    "⇐⇒⇔⇦⇧⇨⇩"
    "⬅⬆➡⬇"
    "◀◁◂◃◄"
    "▶▷▸▹►▻"
    "⏴⏵"
    "➜➝➞➟➠➤"
)

RIGHT_ARROW_CHARS = frozenset("→⟶⟹⇒⇨➡▶▷▸▹►▻⏵➜➝➞➟➠➤")
LEFT_ARROW_CHARS = frozenset("←⟵⟸⇐⇦⬅◀◁◂◃◄⏴")
UP_ARROW_CHARS = frozenset("↑↖↗⇧⬆")
DOWN_ARROW_CHARS = frozenset("↓↘↙⇩⬇")
BIDI_HORIZONTAL_ARROW_CHARS = frozenset("↔⟷⇔")
BIDI_VERTICAL_ARROW_CHARS = frozenset("↕")
