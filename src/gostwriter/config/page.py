"""Страница, колонтитулы и настройки Word (settings.xml).

Контракт: ``setup/page.py`` читает ``cfg.page`` и ``cfg.word``; ``setup/headers_footers.py`` читает
``cfg.header_footer``. Значения якорей (``default_tab``) раскрываются ``DocConfig.resolve_anchor``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal


@dataclass
class Margins:
    """Поля страницы, мм."""

    top_mm: float = 25.0
    bottom_mm: float = 15.0
    left_mm: float = 25.0
    right_mm: float = 10.0
    gutter_mm: float = 0.0


@dataclass
class PageConfig:
    """Формат листа и поля (``setup/page.py::configure_page_setup``)."""

    width_mm: float = 210.0
    height_mm: float = 297.0
    margins: Margins = field(default_factory=Margins)
    header_distance_mm: float = 10.0
    footer_distance_mm: float = 10.0
    different_first_page: bool = True   # применяется только к первой секции


@dataclass
class PageNumberSpec:
    """Номер страницы (поле PAGE).

    ``where``: ``"top"`` — верхний колонтитул (``sec0.header``), ``"bottom"`` — нижний (``sec0.footer``).
    ``align``: ``None`` — выравнивание даёт стиль ``style`` (сегодня "header" — по центру; прямой ``w:jc`` не пишется);
    значение — прямое выравнивание абзаца (новая возможность, сегодня не используется).
    ``font``/``size_pt`` — шрифт и кегль PAGE-поля (``add_field(font_name=..., font_size_pt=...)``).
    """

    where: Literal["top", "bottom"] = "top"
    align: Literal["left", "center", "right"] | None = None
    style: str = field(default="header", metadata={"ref": "paragraph"})
    field_code: str = "PAGE"
    font: str = "Times New Roman"
    size_pt: float = 14.0


@dataclass
class DocCodeSpec:
    """Шифр документа во втором абзаце верхнего колонтитула (пишется, только если ``where == "top"``)."""

    text: str = ""
    style: str = field(default="header", metadata={"ref": "paragraph"})
    placement: Literal["below_number"] = "below_number"
    font: str = "Times New Roman"
    size_pt: float = 14.0


@dataclass
class HeaderFooterSpec:
    """Колонтитулы: номер страницы и (опционально) шифр. ``doc_code=None`` — шифра нет."""

    page_number: PageNumberSpec = field(default_factory=PageNumberSpec)
    doc_code: DocCodeSpec | None = None


@dataclass
class WordSettings:
    """Настройки word/settings.xml и служебные флаги setup."""

    auto_hyphenation: bool = True
    hyphenation_zone_dxa: int = 425
    consecutive_hyphen_limit: int = 3
    update_fields_on_open: bool = True
    # "each_page" -> w:footnotePr/w:numRestart="eachPage"; None — не писать (сегодня при restart_footnotes_each_page=False)
    restart_footnotes: Literal["each_page", "each_section", "continuous"] | None = "each_page"
    clean_quick_styles: bool = True     # скрыть встроенные стили Word из галереи (_hide_builtin_quick_styles)
    default_tab: float | str = "@first_line"   # w:defaultTabStop: см или якорь
