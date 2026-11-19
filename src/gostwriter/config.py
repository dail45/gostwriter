"""Конфигурация библиотеки GostWriter, пресеты стандартов и загрузка из config.toml."""

from __future__ import annotations

import tomllib
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from .enums import DashStyle, NestedListIndentMode, PageNumberPosition, StandardPreset


def mm_to_dxa(mm: float) -> int:
    """Перевести миллиметры в dxa (twentieths of a point)."""
    return round(mm * 1440.0 / 25.4)


def cm_to_dxa(cm: float) -> int:
    """Перевести сантиметры в dxa (twentieths of a point)."""
    return mm_to_dxa(cm * 10.0)


def list_level_indent_dxa(cfg: "StyleConfig", ilvl: int) -> tuple[int, int]:
    """Возвращает (left_dxa, first_line_dxa) для уровня списка ilvl."""
    base_first_line = cfg.first_line_dxa  # 709 dxa (1.25 см)
    if ilvl <= 0:
        return (0, base_first_line)

    if cfg.nested_list_indent_mode is NestedListIndentMode.STAIRCASE:
        # Вариант Б: перенос 1-го вложенного уровня на 1.25 см, маркер на 2.5 см
        return (ilvl * base_first_line, base_first_line)

    # Вариант А (дефолт): перенос всегда в 0 см;
    # для ilvl=1 сохраняем точный cfg.nested_list_dxa (992 dxa / 1.75 см),
    # для более глубоких уровней прибавляем тот же шаг.
    step = max(cfg.nested_list_dxa - base_first_line, 0)
    return (0, cfg.nested_list_dxa + (ilvl - 1) * step)


@dataclass
class StyleConfig:
    """Полная конфигурация геометрии страницы, типографики и нюансов стандарта."""

    preset: StandardPreset = StandardPreset.VKR_DIK_2018

    # Типографика тире (по умолчанию em dash U+2014)
    dash: DashStyle = DashStyle.EM_DASH
    range_dash: DashStyle = DashStyle.EN_DASH
    empty_cell_dash: str | None = None

    # Шрифты и размеры
    font_body: str = "Times New Roman"
    font_code: str = "Courier New"
    font_math: str = "Cambria Math"
    size_body_pt: float = 14.0
    size_table_pt: float = 12.0
    size_note_pt: float = 12.0
    size_example_pt: float = 12.0
    size_footnote_pt: float = 12.0
    size_code_pt: float = 10.0
    size_inline_code_pt: float = 12.0
    size_header_pt: float = 14.0
    language: str = "ru-RU"

    # Поля и формат страницы А4
    page_width_mm: float = 210.0
    page_height_mm: float = 297.0
    margin_top_mm: float = 25.0
    margin_bottom_mm: float = 15.0
    margin_left_mm: float = 25.0
    margin_right_mm: float = 10.0
    gutter_mm: float = 0.0
    header_distance_mm: float = 10.0
    footer_distance_mm: float = 10.0

    # Абзацные параметры и списки
    line_spacing: float = 1.5
    first_line_cm: float = 1.25
    nested_list_cm: float = 1.75
    nested_list_indent_mode: NestedListIndentMode = NestedListIndentMode.ZERO
    caption_line_spacing: float = 1.5

    # Настройки Word
    auto_hyphenation: bool = True
    hyphenation_zone_dxa: int = 425
    consecutive_hyphen_limit: int = 3
    update_fields_on_open: bool = True
    restart_footnotes_each_page: bool = True
    clean_quick_styles: bool = True

    # Нумерация страниц и колонтитулы
    page_number_pos: PageNumberPosition = PageNumberPosition.TOP_WITH_CODE
    different_first_page_header_footer: bool = True
    doc_code: str = "41287462.ДП26.101201109 81"

    # Специфические правила стандартов (ВКР по Дику vs ГОСТ 7.32-2017)
    h1_all_caps: bool = True
    h1_align_center: bool = True
    h1_first_line_cm: float = 0.0
    label_letter_spacing: bool = True
    table_header_bold: bool = True
    table_caption_align_to_table: bool = True
    table_continuation_italic: bool = True
    formula_space_before_pt: float = 6.0
    formula_space_after_pt: float = 6.0
    explication_start_cm: float = 0.0
    explication_left_cm: float = 2.8
    explication_tab_symbol_cm: float = 1.3
    explication_tab_dash_cm: float = 2.1
    footnote_closing_paren: bool = True
    appendix_title_all_caps: bool = True
    example_bold: bool = True
    example_italic: bool = True
    code_shading_hex: str | None = "F7F7F7"
    code_borders: bool = True
    toc_hanging_indent: bool = False
    toc_extra_indent_chars: bool = False

    def __post_init__(self) -> None:
        self.dash = DashStyle.parse(self.dash)
        self.range_dash = DashStyle.parse(self.range_dash)
        self.preset = StandardPreset.parse(self.preset)
        self.nested_list_indent_mode = NestedListIndentMode.parse(self.nested_list_indent_mode)
        if not isinstance(self.page_number_pos, PageNumberPosition):
            self.page_number_pos = PageNumberPosition(self.page_number_pos)
        if self.code_shading_hex == "":
            self.code_shading_hex = None

    @property
    def dash_char(self) -> str:
        """Символ тире для текстов, списков и подписей."""
        return str(self.dash)

    @property
    def range_dash_char(self) -> str:
        """Символ тире для числовых интервалов без единиц."""
        return str(self.range_dash)

    @property
    def effective_empty_cell_dash(self) -> str:
        """Символ прочерка в пустой ячейке таблицы."""
        return self.empty_cell_dash if self.empty_cell_dash is not None else self.dash_char

    @property
    def body_width_mm(self) -> float:
        """Ширина текстового поля страницы в миллиметрах."""
        return self.page_width_mm - self.margin_left_mm - self.margin_right_mm - self.gutter_mm

    @property
    def body_width_dxa(self) -> int:
        """Ширина текстового поля страницы в dxa."""
        return mm_to_dxa(self.body_width_mm)

    @property
    def center_tab_dxa(self) -> int:
        """Позиция центральной табуляции полосы набора в dxa."""
        return round(self.body_width_dxa / 2.0)

    @property
    def first_line_dxa(self) -> int:
        """Абзацный отступ 1-й строки (и базовый отступ списков) в dxa."""
        return cm_to_dxa(self.first_line_cm)

    @property
    def nested_list_dxa(self) -> int:
        """Абзацный отступ вложенного цифрового перечисления в dxa."""
        return cm_to_dxa(self.nested_list_cm)

    @property
    def explication_first_line_cm(self) -> float:
        """Вычисленный first_line_indent (отрицательный выступ) для стиля экспликации."""
        return round(self.explication_start_cm - self.explication_left_cm, 4)

    @property
    def explication_tabs_dxa(self) -> list[tuple[str, int]]:
        """Позиции табуляций для экспликации (символ, тире, расшифровка) в dxa."""
        return [
            ("left", cm_to_dxa(self.explication_tab_symbol_cm)),
            ("left", cm_to_dxa(self.explication_tab_dash_cm)),
            ("left", cm_to_dxa(self.explication_left_cm)),
        ]

    def with_overrides(self, **kwargs: Any) -> "StyleConfig":
        """Вернуть копию конфигурации с переопределёнными полями."""
        return replace(self, **kwargs)

    @classmethod
    def vkr(cls, **overrides: Any) -> "StyleConfig":
        """Пресет оформления ВКР по учебному пособию Д.И. Дика (2018)."""
        cfg = cls(preset=StandardPreset.VKR_DIK_2018)
        return cfg.with_overrides(**overrides) if overrides else cfg

    @classmethod
    def gost_732_2017(cls, *, amendment_right_10mm: bool = False, **overrides: Any) -> "StyleConfig":
        """Пресет оформления отчётов о НИР строго по ГОСТ 7.32-2017."""
        right_mm = 10.0 if amendment_right_10mm else 15.0
        cfg = cls(
            preset=StandardPreset.GOST_732_2017,
            margin_top_mm=20.0,
            margin_bottom_mm=20.0,
            margin_left_mm=30.0,
            margin_right_mm=right_mm,
            page_number_pos=PageNumberPosition.BOTTOM_CENTER,
            doc_code="",
            size_note_pt=14.0,
            size_example_pt=14.0,
            caption_line_spacing=1.0,
            h1_all_caps=False,
            h1_align_center=False,
            h1_first_line_cm=1.25,
            label_letter_spacing=False,
            table_header_bold=False,
            table_caption_align_to_table=False,
            table_continuation_italic=False,
            formula_space_before_pt=14.0,
            formula_space_after_pt=14.0,
            explication_start_cm=1.25,
            explication_left_cm=4.5,
            explication_tab_symbol_cm=2.3,
            explication_tab_dash_cm=3.8,
            footnote_closing_paren=False,
            appendix_title_all_caps=False,
            example_bold=False,
            example_italic=False,
            code_shading_hex=None,
            code_borders=False,
            toc_hanging_indent=True,
            toc_extra_indent_chars=True,
        )
        return cfg.with_overrides(**overrides) if overrides else cfg

    @classmethod
    def for_preset(cls, preset: StandardPreset | str, **overrides: Any) -> "StyleConfig":
        """Создать базовую конфигурацию для указанного пресета."""
        p = StandardPreset.parse(preset)
        if p is StandardPreset.GOST_732_2017:
            return cls.gost_732_2017(**overrides)
        return cls.vkr(**overrides)

    @classmethod
    def from_toml(
        cls,
        path: str | Path,
        *,
        preset: StandardPreset | str | None = None,
        **overrides: Any,
    ) -> "StyleConfig":
        """Загрузить StyleConfig из TOML-файла (с поддержкой [general], [typography], [presets.*])."""
        raw = tomllib.loads(Path(path).read_text(encoding="utf-8"))
        general = raw.get("general", {})
        typography = raw.get("typography", {})
        presets_tbl = raw.get("presets", {})

        chosen_preset = StandardPreset.parse(preset or general.get("default_preset", StandardPreset.VKR_DIK_2018))
        cfg = cls.for_preset(chosen_preset)

        merged: dict[str, Any] = {}
        for key in ("dash", "range_dash", "empty_cell_dash", "nested_list_indent_mode"):
            if key in general:
                merged[key] = general[key]

        valid_fields = {f for f in cls.__dataclass_fields__}
        for src in (typography, presets_tbl.get(chosen_preset.value, {})):
            for k, v in src.items():
                if k in valid_fields:
                    merged[k] = v

        merged.update(overrides)
        return cfg.with_overrides(**merged) if merged else cfg


def load_config(
    preset: StandardPreset | str | None = None,
    toml_path: str | Path | None = None,
    **overrides: Any,
) -> StyleConfig:
    """Загрузить конфигурацию из явного TOML-файла, ./config.toml или встроенного пресета."""
    candidate = Path(toml_path) if toml_path is not None else Path.cwd() / "config.toml"
    if candidate.is_file():
        return StyleConfig.from_toml(candidate, preset=preset, **overrides)
    chosen = preset or StandardPreset.VKR_DIK_2018
    return StyleConfig.for_preset(chosen, **overrides)
