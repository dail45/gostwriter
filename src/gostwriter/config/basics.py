"""Basics — базовые параметры билдера пресета (шрифты, кегли, интервал, отступы, тире, язык).

Basics НЕ хранятся ссылками внутри стилей: билдер «разворачивает» их в конкретные значения стилей,
нумерации и elements. Поменять их после сборки без потери правок — ``DocConfig.with_basics(**changes)``.
"""

from __future__ import annotations

from dataclasses import dataclass

from ..enums import DashStyle, NestedListIndentMode


@dataclass
class Basics:
    """Базовые настройки документа (значения по умолчанию = текущие умолчания библиотеки)."""

    font_body: str = "Times New Roman"
    font_code: str = "Courier New"
    font_math: str = "Cambria Math"
    size_body_pt: float = 14.0
    size_small_pt: float = 12.0     # таблицы, сноски, код в тексте, (ВКР) примечания и примеры
    size_code_pt: float = 10.0
    line_spacing: float = 1.5
    first_line_cm: float = 1.25
    nested_list_cm: float = 1.75
    nested_list_mode: NestedListIndentMode = NestedListIndentMode.ZERO
    dash: DashStyle = DashStyle.EM_DASH
    range_dash: DashStyle = DashStyle.EN_DASH
    language: str = "ru-RU"

    def __post_init__(self) -> None:
        self.dash = DashStyle.parse(self.dash)
        self.range_dash = DashStyle.parse(self.range_dash)
        self.nested_list_mode = NestedListIndentMode.parse(self.nested_list_mode)
