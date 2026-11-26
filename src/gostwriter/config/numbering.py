"""Схемы нумерации (word/numbering.xml): заголовки, перечисления, список источников.

Контракт для setup/numbering.py:

* ``DocConfig.numbering`` — упорядоченный словарь ``ключ -> NumberingDef``; порядок = порядок вставки
  ``w:abstractNum`` (``headings``, ``headings_builtin``, ``list_dash``, ``list_alpha``, ``list_digit``, ``bibliography``).
* ``abstract_id`` = логический id схемы (он же ``w:numId`` при создании «с нуля»): 1, 2, 3, 4, 5, 7.
* Отступы уровней хранятся ГОТОВЫМИ ЦЕЛЫМИ dxa (``left_dxa``/``first_line_dxa``): режимы вложенных списков
  ZERO/STAIRCASE уже раскрыты билдером (``nested_indent_dxa``).
* ``NumberingLevel.style`` — ключ абзацного стиля (``w:pStyle`` уровня). Setup ищет стиль в документе по его
  ``name``, при неудаче берёт ``style_id`` из конфигурации (как ``_sid`` в текущем коде).
* «Ключи сопоставления» режима preserve_existing: ``match_styles`` (ключи стилей -> тем же способом id) и
  ``match_style_ids`` (литеральные styleId вроде ``"VkrH1"``); перебор — сначала ``match_styles`` по порядку,
  затем ``match_style_ids``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

from ..enums import NestedListIndentMode


@dataclass
class NumberingLevel:
    """Один уровень (w:lvl)."""

    fmt: Literal["decimal", "bullet", "russianLower", "lowerLetter", "upperLetter", "lowerRoman"]
    text: str                                       # "%1.%2", "—", "%1)"
    start: int = 1
    suffix: Literal["space", "tab", "nothing"] = "space"
    align: Literal["left", "center", "right"] = "left"   # w:lvlJc
    left_dxa: int = 0                               # w:ind/@w:left
    first_line_dxa: int = 709                       # w:ind/@w:firstLine
    font: str | None = None                         # w:rPr/w:rFonts; None -> Basics.font_body (билдер заполняет явно)
    style: str | None = field(default=None, metadata={"ref": "paragraph"})  # ключ pStyle уровня


@dataclass
class NumberingDef:
    """Абстрактная схема нумерации + экземпляр ``w:num``."""

    abstract_id: int
    multilevel: bool                                # True -> multiLevelType="multilevel", False -> "singleLevel"
    levels: list[NumberingLevel] = field(default_factory=list)
    match_styles: list[str] = field(default_factory=list, metadata={"ref": "paragraph"})
    match_style_ids: list[str] = field(default_factory=list)


def nested_indent_dxa(
    first_line_dxa: int,
    nested_list_dxa: int,
    mode: NestedListIndentMode,
    ilvl: int,
) -> tuple[int, int]:
    """(left_dxa, first_line_dxa) уровня списка ``ilvl`` — отступы уровня вложенных списков (режимы ZERO / STAIRCASE)."""
    if ilvl <= 0:
        return (0, first_line_dxa)
    if mode is NestedListIndentMode.STAIRCASE:
        return (ilvl * first_line_dxa, first_line_dxa)
    step = max(nested_list_dxa - first_line_dxa, 0)
    return (0, nested_list_dxa + (ilvl - 1) * step)
