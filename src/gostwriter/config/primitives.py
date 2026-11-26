"""Примитивы конфигурации v2: свойства run/абзаца, табуляции, линии границ, якоря позиций.

Соглашение о ``None``: у ``RunProps`` и ``ParaProps`` значение ``None`` означает «в styles.xml не писать»
(для ``first_line_cm`` / ``left_cm`` / ``right_cm`` — «снять атрибут w:ind», как делает текущий setup).
Билдеры пресетов заполняют ВСЕ свойства явно (как сегодня setup/styles.py), поэтому ``None`` в готовых
пресетах встречается только там, где setup сегодня ничего не пишет.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

# --------------------------------------------------------------------------------------
# Якоря позиций, зависящие от геометрии страницы (вычисляются в DocConfig.resolve_anchor)
# --------------------------------------------------------------------------------------

ANCHOR_BODY_WIDTH = "@body_width"   # ширина полосы набора, dxa = mm_to_dxa(body_width_mm)
ANCHOR_BODY_CENTER = "@body_center"  # round(body_width_dxa / 2.0)
ANCHOR_FIRST_LINE = "@first_line"   # cm_to_dxa(basics.first_line_cm)
ANCHORS: tuple[str, ...] = (ANCHOR_BODY_WIDTH, ANCHOR_BODY_CENTER, ANCHOR_FIRST_LINE)

Align = Literal["left", "center", "right", "justify"]


@dataclass
class RunProps:
    """Свойства символов (w:rPr). ``None`` — не писать."""

    font: str | None = None            # пишется во все 4 атрибута w:rFonts (ascii/hAnsi/eastAsia/cs)
    size_pt: float | None = None       # w:sz и w:szCs = round(pt * 2)
    bold: bool | None = None           # w:b и w:bCs (False -> w:val="0")
    italic: bool | None = None         # w:i и w:iCs
    underline: bool | None = None
    all_caps: bool | None = None       # w:caps
    small_caps: bool | None = None
    color: str | None = None           # "000000"
    spacing_twips: int | None = None   # разрядка w:spacing (30 = 1,5 пт)
    superscript: bool | None = None
    lang: str | None = None            # w:lang val/eastAsia; bidi всегда "ar-SA" (так делает xml_utils.set_lang)


@dataclass
class Tab:
    """Позиция табуляции.

    ``pos``: ``float`` — сантиметры от левого поля (в dxa через ``cm_to_dxa``) или строка-якорь из
    ``ANCHORS`` (``"@body_width"``, ``"@body_center"``, ``"@first_line"``), разворачиваемая
    ``DocConfig.resolve_anchor(pos)`` при записи стиля.
    """

    kind: Literal["left", "center", "right", "decimal"]
    pos: float | str
    leader: Literal["none", "dot", "hyphen", "underscore"] = "none"  # "none" -> атрибут w:leader не пишется


@dataclass
class BorderLine:
    """Линия границы абзаца или таблицы.

    Для таблиц: ``style="nil"`` пишется только как ``w:val="nil"``; иначе ``w:val``, ``w:sz=size_eighths``,
    ``w:space=space_pt``, ``w:color``. Для абзаца текущий setup пишет: single / sz=4 / space=4 / B0B0B0.
    """

    style: Literal["single", "double", "dotted", "nil"] = "single"
    size_eighths: int = 4      # 4 = 0,5 пт
    color: str = "000000"      # "auto" для nil
    space_pt: int = 0


@dataclass
class ParaProps:
    """Свойства абзаца (w:pPr без numPr). ``None`` — не писать (для отступов — снять атрибут)."""

    align: Align | None = None
    first_line_cm: float | None = None   # < 0 -> выступ (hanging)
    left_cm: float | None = None
    right_cm: float | None = None
    space_before_pt: float | None = None
    space_after_pt: float | None = None
    line_spacing: float | None = None    # множитель (python-docx: lineRule=auto)
    line_rule: Literal["auto", "exact", "at_least"] | None = None  # None = "auto"; сегодня не используется
    keep_next: bool | None = None
    keep_lines: bool | None = None
    page_break_before: bool | None = None
    widow_control: bool | None = None
    suppress_hyphens: bool | None = None  # w:suppressAutoHyphens
    contextual_spacing: bool | None = None
    outline_level: int | None = None      # 0..8; 9 = основной текст; None — не писать
    tabs: list[Tab] | None = None         # None — удалить w:tabs из стиля
    # Порядок записи сторон в XML фиксирован: top, left, bottom, right (как set_p_borders)
    borders: dict[Literal["top", "bottom", "left", "right"], BorderLine] | None = None
    shading: str | None = None            # fill hex, w:shd val=clear color=auto


@dataclass
class DirectFormat:
    """Прямое форматирование абзаца поверх стиля (аргументы add_text); ``None`` — не передавать."""

    align: Align | None = None
    space_before_pt: float | None = None
    space_after_pt: float | None = None
    first_line_cm: float | None = None
    left_indent_cm: float | None = None
    right_indent_cm: float | None = None
    line_spacing: float | None = None
    keep_with_next: bool | None = None
    suppress_hyphens: bool | None = None


@dataclass
class NumberingRef:
    """Привязка стиля к схеме нумерации: ключ ``NumberingDef`` и уровень (ilvl).

    ``ParagraphStyleDef.numbering = None`` означает «numPr в стиле очистить» (как ``num_id=None`` и
    ``"inherit"`` в текущем setup).
    """

    numbering: str = field(default="", metadata={"ref": "numbering"})
    level: int = 0
