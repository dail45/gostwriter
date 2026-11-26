"""Спецификации элементов документа: как каждая функция authoring применяет стили и тексты-метки.

Контракт для authoring/: в коде функций не должно оставаться литералов оформления (меток, интервалов,
границ, кеглей). Всё берётся из ``cfg.elements.<область>`` и стилей по ключу (``cfg.styles[key]``).
Поля с ``metadata={"ref": ...}`` — ссылки на ключи стилей/форматов; ``DocConfig.validate()`` проверяет их.

Шаблоны строк (``{num}``, ``{dash}``, ``{title}``, ``{label}``, ``{idx}`` ...) подставляются через
``str.format``; ``{dash}`` — ``cfg.dash_char``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

from ..enums import ListKind
from .primitives import Align, BorderLine, DirectFormat, RunProps


def _p(default: str | None) -> str | None:
    return field(default=default, metadata={"ref": "paragraph"})  # type: ignore[return-value]


def _c(default: str | None = None) -> str | None:
    return field(default=default, metadata={"ref": "character"})  # type: ignore[return-value]


def _t(default: str) -> str:
    return field(default=default, metadata={"ref": "table"})  # type: ignore[return-value]


def _n(default: str) -> str:
    return field(default=default, metadata={"ref": "numbering"})  # type: ignore[return-value]


def _plist(*keys: str):
    return field(default_factory=lambda: tuple(keys), metadata={"ref": "paragraph"})


def _df(align: Align | None = "center", sb: float = 0.0, sa: float = 0.0, ls: float = 1.0) -> DirectFormat:
    """Формат абзаца титульного листа НИР (_add_tp_para: suppress_hyphens=True всегда)."""
    return DirectFormat(align=align, space_before_pt=sb, space_after_pt=sa, line_spacing=ls, suppress_hyphens=True)


def _dash_border() -> BorderLine:
    return BorderLine(style="single", size_eighths=4, color="000000", space_pt=0)


# ======================================================================================
# Общие кирпичики
# ======================================================================================


@dataclass
class Spacer:
    """Пустой абзац-разделитель после блока (в коде повторялся: таблицы, листинги, выноски)."""

    style: str = _p("no_indent")  # type: ignore[assignment]
    space_before_pt: float = 0.0
    space_after_pt: float = 6.0


@dataclass
class CaptionSpec:
    """Подпись («Таблица N — ...», «Рисунок N — ...»).

    Рендер: ``label`` + ``after_label.format(num=, dash=, title=)`` (или ``after_label_no_title``, если заголовка нет).
    Если ``label_char_style`` не None — метка отдельным run-ом со стилем ``label_char_style`` (``Span(label, style=...)``),
    остаток — вторым run-ом; если None — один run ``label + остаток``.
    """

    style: str = _p("table_caption")  # type: ignore[assignment]
    label: str = "Таблица"
    label_char_style: str | None = _c(None)
    after_label: str = " {num} {dash} {title}"
    after_label_no_title: str = " {num}"


# ======================================================================================
# Заголовки и списки
# ======================================================================================


@dataclass
class HeadingsSpec:
    """Заголовки: ключи стилей уровней 1..9, без номера, вне оглавления, пункт без заголовка."""

    levels: tuple[str, ...] = _plist(*[f"heading_{i}" for i in range(1, 10)])  # type: ignore[assignment]
    unnumbered: str = _p("heading_unnumbered")  # type: ignore[assignment]
    no_toc: str = _p("heading_no_toc")  # type: ignore[assignment]
    point: str = _p("point")  # type: ignore[assignment]

    @property
    def max_level(self) -> int:
        """Максимальный допустимый уровень нумерованного заголовка (= число стилей уровней)."""
        return len(self.levels)


@dataclass
class ListKindSpec:
    """Вид перечисления: абзацный стиль и схема нумерации (ключ ``cfg.numbering``)."""

    style: str = _p("list_dash")  # type: ignore[assignment]
    numbering: str = _n("list_dash")  # type: ignore[assignment]


@dataclass
class ListPunctuation:
    """Авторасстановка знаков в элементах перечисления (п. 6.4.6 ГОСТ 7.32-2017)."""

    auto: bool = True                      # add_list(auto_punctuate=...) по умолчанию
    sep_simple: str = ","                  # разделитель простого перечисления
    sep_complex: str = ";"                 # разделитель сложного/многоуровневого
    end: str = "."                         # завершение последнего элемента (add_list punct_end)
    before_children: str = ":"             # окончание элемента с вложенным списком
    terminal_marks: tuple[str, ...] = (";", ".", ",", ":", "!", "?")   # уже стоящее окончание — не дублировать
    separator_marks: tuple[str, ...] = (";", ",")                      # заменяемые окончания
    complex_chars: str = ",;:.!?…()[]«»\"„“”'—–"                       # знаки, делающие перечисление «сложным»
    numeric_join_regex: str = r"(?<=\d)[,.–—](?=\d)"                   # знак между цифрами — часть числа
    hyphen_as_dash_marker: str = " - "                                 # дефис вместо тире -> «сложное»


@dataclass
class LetterPolicy:
    """Буквенные перечисления по ГОСТ: алфавит Word, запрещённые буквы, лимит, переполнение."""

    alphabet: str = "абвгдежзиклмнопрстуфхцчшщыэюя"   # 29 букв russianLower
    forbidden: str = "ёйзочьыъ"
    max_items: int = 25                                # дальше — overflow
    overflow: Literal["digit", "error"] = "digit"      # "digit": весь список переключается на «1)»
    strict: bool = True                                # add_list(strict_gost_letters=...) по умолчанию


@dataclass
class ListsSpec:
    """Перечисления и список источников."""

    dash: ListKindSpec = field(default_factory=lambda: ListKindSpec("list_dash", "list_dash"))
    letter: ListKindSpec = field(default_factory=lambda: ListKindSpec("list_alpha", "list_alpha"))
    digit: ListKindSpec = field(default_factory=lambda: ListKindSpec("list_digit", "list_digit"))
    bibliography: ListKindSpec = field(default_factory=lambda: ListKindSpec("bibliography", "bibliography"))
    nested_default: ListKind = ListKind.DIGIT          # вид вложенных уровней (ListItem.kind по умолчанию)
    punctuation: ListPunctuation = field(default_factory=ListPunctuation)
    letters: LetterPolicy = field(default_factory=LetterPolicy)

    def kind(self, kind: ListKind) -> ListKindSpec:
        """Спецификация вида списка по ``ListKind``."""
        return {
            ListKind.DASH: self.dash,
            ListKind.LETTER: self.letter,
            ListKind.DIGIT: self.digit,
            ListKind.BIBLIOGRAPHY: self.bibliography,
        }[kind]


# ======================================================================================
# Таблицы, рисунки, формулы
# ======================================================================================


@dataclass
class TableSpec:
    """Таблица (``add_table``)."""

    format: str = _t("gost_table")  # type: ignore[assignment]
    caption: CaptionSpec = field(default_factory=CaptionSpec)
    caption_align_to_table: bool = False       # левый отступ подписи = (body_width_mm - ширина таблицы) / 20, см
    caption_space_after_pt: float = 6.0
    caption_space_after_with_unit_pt: float = 2.0     # если есть строка единиц (unit_right)
    caption_keep_with_next: bool = True
    continuation_template: str = "Продолжение таблицы {num}"   # справочно: add_table берёт готовую строку от вызывающего
    continuation_space_before_pt: float = 6.0
    continuation_italic: bool = False
    unit_style: str = _p("table_caption")  # type: ignore[assignment]
    unit_format: DirectFormat = field(
        default_factory=lambda: DirectFormat(align="right", space_before_pt=0.0, space_after_pt=4.0, keep_with_next=True)
    )
    header_style: str = _p("table_header")  # type: ignore[assignment]
    body_style: str = _p("table_body")  # type: ignore[assignment]
    footer_notes_style: str = _p("table_body")  # type: ignore[assignment]
    default_col_align: Literal["left", "center", "right"] = "left"
    nil_border: BorderLine = field(default_factory=lambda: BorderLine("nil", 0, "auto", 0))   # no_inner_h / no_bottom_border
    header_separator_border: BorderLine = field(default_factory=_dash_border)   # низ шапки при no_inner_h
    footer_notes_border: BorderLine = field(default_factory=_dash_border)       # верх строки примечаний
    double_split_line: BorderLine = field(default_factory=lambda: BorderLine("double", 4, "000000", 0))
    trailing_spacer: Spacer | None = field(default_factory=Spacer)


@dataclass
class FigureSpec:
    """Рисунок (``add_figure``)."""

    image_style: str = _p("figure")  # type: ignore[assignment]
    caption: CaptionSpec = field(
        default_factory=lambda: CaptionSpec(style="figure_caption", label="Рисунок", label_char_style=None)
    )
    legend_style: str = _p("no_indent")  # type: ignore[assignment]
    legend_format: DirectFormat = field(
        default_factory=lambda: DirectFormat(
            align="center", space_before_pt=0.0, space_after_pt=4.0, line_spacing=1.0, keep_with_next=True
        )
    )
    order: tuple[str, ...] = ("image", "legend", "note", "caption")   # порядок блоков под рисунком


@dataclass
class DikLayout:
    """Эвристика динамических табуляций «где» по методичке Дика (``_calc_dik_where_tabs_dxa``)."""

    char_width_factor: float = 0.58          # ширина среднего знака = size_pt * 20 * factor, dxa
    label_width_chars: float = 4.5           # «где » + зазор, в знаках
    dash_width_factor: float = 1.35          # « —» = size_pt * 20 * factor
    space_after_dash_factor: float = 0.45
    first_tab_kind: Literal["left", "center", "right"] = "right"   # табуляция конца тире
    second_tab_kind: Literal["left", "center", "right"] = "left"   # табуляция начала описания
    align: Align = "justify"                 # w:jc = both
    # оценка ширины глифа (_char_visible_len)
    narrow_chars: str = "ijltfr!,.:;'\"|"
    narrow_width: float = 0.4
    medium_chars: str = "()[]{}/\\·-–—"
    medium_width: float = 0.6
    wide_chars: str = "MWmwЖШЩЮ"
    wide_width: float = 1.3
    upper_width: float = 1.15
    default_width: float = 1.0
    script_chars: str = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓₕₖₗₘₙₚₛₜ"
    script_factor: float = 0.7               # множитель для индексов


@dataclass
class ExplicationSpec:
    """Экспликация («где ...»).

    ``mode="tabs"`` (ГОСТ): строка ``{prefix}{symbol}{after_symbol}{desc}{punct}``, табуляции и отступы — в стиле.
    ``mode="dik_dynamic"`` (ВКР): те же строки, но абзацу дополнительно ставятся динамические табуляции
    (right, left), ``w:ind left=hanging=pos_desc``, ``w:jc=both`` (расчёт — ``dik``), все строки кроме последней
    ``keep_with_next``, если ``keep_with_next_rows``.
    ``prefix`` первой строки — ``first_prefix.format(label=label)``, остальных — ``next_prefix``.
    ``start_cm``/``left_cm``/``tab_symbol_cm``/``tab_dash_cm`` — значения, из которых билдер заполнил стиль
    в режиме "tabs" (authoring их не читает; для "dik_dynamic" — справочные).
    """

    style: str = _p("explication")  # type: ignore[assignment]
    label: str = "где"
    mode: Literal["tabs", "dik_dynamic"] = "tabs"
    first_prefix: str = "{label}\t"
    next_prefix: str = "\t"
    after_symbol: str = "\t{dash}\t"          # " {dash}\t" в режиме dik_dynamic
    punct_separator: str = ";"
    punct_last: str = "."
    punct_keep_endings: tuple[str, ...] = (".", ";")   # описание уже оканчивается так — знак не добавлять
    keep_with_next_rows: bool = False
    start_cm: float = 0.0
    left_cm: float = 2.8
    tab_symbol_cm: float = 1.3
    tab_dash_cm: float = 2.1
    dik: DikLayout = field(default_factory=DikLayout)


@dataclass
class FormulaSpec:
    """Формула (``add_formula``)."""

    style: str = _p("formula")  # type: ignore[assignment]
    number_template: str = "({num})"          # перед номером authoring ставит табуляцию (структурно)
    auto_punct: str = ","                     # знак после формулы, если есть экспликация и punct не задан
    omml_font: str = "Cambria Math"           # билдер: Basics.font_math
    omml_size_half_points: int = 28           # билдер: round(Basics.size_body_pt * 2); w:sz/w:szCs в omml_run (28 = 14 пт)
    explication: ExplicationSpec = field(default_factory=ExplicationSpec)


# ======================================================================================
# Примечания, примеры, код, приложения, оглавление, сноски, выноски
# ======================================================================================


@dataclass
class NoteSpec:
    """Примечание (``add_note``)."""

    style: str = _p("note")  # type: ignore[assignment]
    label_single: str = "Примечание"
    label_plural: str = "Примечания"
    label_char_style: str | None = _c(None)   # "letter_spaced" в ВКР (Span-метка); None — простая строка
    single_after_label: str = " {dash} "
    title_format: DirectFormat = field(default_factory=lambda: DirectFormat(space_after_pt=0.0, keep_with_next=True))
    item_template: str = "{idx} "
    item_format: DirectFormat = field(default_factory=lambda: DirectFormat(space_before_pt=0.0, space_after_pt=0.0))
    last_item_space_after_pt: float = 6.0     # у последнего пункта; «Примеры» оформляются так же, как «Примечания» (Дик 5.11)


@dataclass
class ExampleSpec(NoteSpec):
    """Пример (``add_example``) — те же поля, что у примечания, другие умолчания."""

    style: str = _p("example")  # type: ignore[assignment]
    label_single: str = "Пример"
    label_plural: str = "Примеры"


@dataclass
class CodeBlockSpec:
    """Листинг (``add_code_block``)."""

    style: str = _p("code_block")  # type: ignore[assignment]
    caption_style: str = _p("normal")  # type: ignore[assignment]
    caption_format: DirectFormat = field(
        default_factory=lambda: DirectFormat(
            space_before_pt=6.0, space_after_pt=4.0, first_line_cm=0.0, keep_with_next=True
        )
    )
    empty_line_text: str = " "                # замена пустой строки листинга
    keep_lines_together: bool = True          # keep_with_next у всех строк, кроме последней
    trailing_spacer: Spacer | None = field(default_factory=Spacer)


@dataclass
class AppendixSpec:
    """Заголовок приложения (``add_appendix_heading``): единый абзац с мягкими переносами."""

    style: str = _p("appendix")  # type: ignore[assignment]
    num_style: str = _p("appendix_num")  # type: ignore[assignment]      # справочно: authoring их не использует
    status_style: str = _p("appendix_status")  # type: ignore[assignment]
    title_style: str = _p("appendix_title")  # type: ignore[assignment]
    label: str = "ПРИЛОЖЕНИЕ"
    code_template: str = "{label} {code}"
    status_template: str = "({status})"
    label_run: RunProps = field(default_factory=lambda: RunProps(bold=True, all_caps=True))
    status_run: RunProps = field(default_factory=lambda: RunProps(bold=False, italic=True, all_caps=False))
    title_upper: bool = True                  # title.upper() перед вставкой
    title_run: RunProps = field(default_factory=lambda: RunProps(bold=True, all_caps=True))


@dataclass
class TocSpec:
    """Оглавление (``add_toc``)."""

    heading: str = "СОДЕРЖАНИЕ"
    heading_style: str = _p("heading_no_toc")  # type: ignore[assignment]
    paragraph_style: str = _p("no_indent")  # type: ignore[assignment]
    levels: str = "1-4"
    field_template: str = 'TOC \\o "{levels}" \\h \\z \\u'
    placeholder: str = "Для обновления оглавления нажмите F9 в Microsoft Word"
    font: str = "Times New Roman"             # шрифт/кегль run-ов поля
    size_pt: float = 14.0
    level_styles: tuple[str, ...] = _plist("toc_1", "toc_2", "toc_3", "toc_4")  # type: ignore[assignment]


@dataclass
class FootnoteSpec:
    """Сноски (``FootnoteManager``)."""

    text_style: str = _p("footnote_text")  # type: ignore[assignment]
    font: str = "Times New Roman"
    size_pt: float = 12.0
    closing_paren: bool = True                # «1)» вместо «1» (ВКР)
    closing_paren_text: str = ")"
    leading_space: str = " "                  # перед текстом сноски
    mark_superscript: bool = True             # знак/номер сноски — верхний индекс


@dataclass
class CalloutSpec:
    """Выноска-рамка (``add_callout_box``)."""

    format: str = _t("callout")  # type: ignore[assignment]
    title_style: str = _p("no_indent")  # type: ignore[assignment]
    title_run: RunProps = field(default_factory=lambda: RunProps(bold=True, italic=True, size_pt=12.0))
    title_space_after_pt: float = 6.0
    title_keep_with_next: bool = True
    trailing_spacer: Spacer | None = field(default_factory=Spacer)


# ======================================================================================
# НИР (ГОСТ 7.32-2017)
# ======================================================================================


@dataclass
class NirDefaults:
    """Умолчания данных НИР (поля dataclass-ов ApprovalBlock / SupervisorEntry / NirTitlePageData ...)."""

    approval_date: str = "«___» ____________ 20___ г."
    signature_placeholder: str = "______________"
    signature_line: str = "______________"
    executor_signature_caption: str = "подпись, дата"
    report_kind: str = "заключительный"
    place: str = "Москва"
    year: int = 2026
    max_supervisors_first_page: int = 4
    abstract_books: int = 1


@dataclass
class NirTitlePageSpec:
    """Титульный лист отчёта о НИР (``add_nir_title_page``)."""

    style: str = _p("no_indent")  # type: ignore[assignment]
    ministry: DirectFormat = field(default_factory=_df)
    org_full: DirectFormat = field(default_factory=_df)
    org_short: DirectFormat = field(default_factory=_df)
    id_first: DirectFormat = field(default_factory=lambda: _df("left", sb=24.0))
    id_next: DirectFormat = field(default_factory=lambda: _df("left"))
    approval_spacer: DirectFormat = field(default_factory=lambda: _df(sb=16.0))
    doc_kind: DirectFormat = field(default_factory=lambda: _df(sb=26.0))
    doc_kind_2: DirectFormat = field(default_factory=lambda: _df(sa=14.0))
    title_nir: DirectFormat = field(default_factory=lambda: _df(sb=4.0, sa=2.0))
    by_topic: DirectFormat = field(default_factory=lambda: _df(sa=2.0))
    title_report: DirectFormat = field(default_factory=lambda: _df(sa=2.0))
    title_single: DirectFormat = field(default_factory=lambda: _df(sb=4.0, sa=2.0))
    report_kind: DirectFormat = field(default_factory=lambda: _df(sa=10.0))
    program_cipher: DirectFormat = field(default_factory=lambda: _df(sb=4.0, sa=4.0))
    book_number: DirectFormat = field(default_factory=lambda: _df(sb=2.0, sa=4.0))
    book_subtitle: DirectFormat = field(default_factory=lambda: _df(sb=4.0, sa=6.0))
    supervisors_spacer: DirectFormat = field(default_factory=lambda: _df(sb=24.0))
    overflow_note: DirectFormat = field(default_factory=lambda: _df("right", sb=12.0, sa=12.0))
    place_year: DirectFormat = field(default_factory=lambda: _df(sb=36.0))
    continuation_title: DirectFormat = field(default_factory=lambda: _df("right", sa=20.0))
    udk_template: str = "УДК {udk}"
    nioktr_template: str = "Рег. № НИОКТР {value}"
    ikrbs_template: str = "Рег. № ИКРБС {value}"
    doc_kind_text: str = "ОТЧЕТ"
    doc_kind_text_2: str = "О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ"
    by_topic_text: str = "по теме:"
    book_template: str = "Книга {n}"
    org_short_template: str = "({short})"                       # сокращённое наименование организации
    report_kind_template: str = "({kind})"                      # вид отчёта (+ этап)
    stage_template: str = "{kind}, {stage}"                     # вид отчёта и номер этапа
    place_year_template: str = "{place} {year}"
    overflow_note_text: str = "Продолжение на следующем листе"
    continuation_text: str = "Продолжение титульного листа"
    # Грифы СОГЛАСОВАНО / УТВЕРЖДАЮ
    approval_format: str = _t("nir_approval")  # type: ignore[assignment]
    approval_space_after_first_pt: float = 2.0
    approval_space_after_pt: float = 1.0
    approval_space_before_pt: float = 0.0
    approval_line_spacing: float = 1.0
    approval_align: Align = "left"
    approval_fractions: tuple[float, float] = (0.5, 0.5)       # доли ширины полосы набора: СОГЛАСОВАНО | УТВЕРЖДАЮ
    approval_cell_run: RunProps = field(default_factory=RunProps)          # font/size = Basics.font_body / size_body_pt
    # Подписи руководителей
    supervisors_format: str = _t("nir_supervisors")  # type: ignore[assignment]
    supervisors_fractions: tuple[float, float, float] = (0.46, 0.28, 0.26)
    supervisors_aligns: tuple[Align, Align, Align] = ("left", "center", "left")
    supervisors_cell_run: RunProps = field(default_factory=RunProps)
    supervisors_signature_caption_size_pt: float = 10.0
    supervisors_line_spacing: float = 1.0
    supervisors_space_before_pt: float = 0.0
    supervisors_space_after_pt: float = 0.0


@dataclass
class NirExecutorsSpec:
    """Список исполнителей (``add_executors_list``)."""

    heading: str = "СПИСОК ИСПОЛНИТЕЛЕЙ"
    style: str = _p("no_indent")  # type: ignore[assignment]
    table_format: str = _t("nir_executors")  # type: ignore[assignment]
    fractions: tuple[float, float, float] = (0.43, 0.30, 0.27)
    aligns: tuple[Align, Align, Align] = ("left", "center", "left")
    suppress_hyphens: tuple[bool, bool, bool] = (True, False, True)   # запрет переносов по графам
    group_heading_format: DirectFormat = field(
        default_factory=lambda: DirectFormat(
            align="left", space_before_pt=8.0, space_after_pt=4.0, line_spacing=1.0,
            keep_with_next=True, suppress_hyphens=True,
        )
    )
    cell_line_spacing: float = 1.0
    cell_space_after_pt: float = 0.0
    signature_caption_size_pt: float = 10.0
    signature_caption_font: str = "Times New Roman"   # Basics.font_body
    section_note_template: str = "({text})"


@dataclass
class NirAbstractSpec:
    """Реферат (``add_nir_abstract``)."""

    heading: str = "РЕФЕРАТ"
    stats_style: str = _p("normal")  # type: ignore[assignment]
    keywords_style: str = _p("no_indent")  # type: ignore[assignment]
    keywords_suppress_hyphens: bool = True
    keywords_separator: str = ", "
    keywords_strip_chars: str = "."                    # завершающие знаки, снимаемые с ключевых слов
    paragraph_style: str = _p("normal")  # type: ignore[assignment]
    stats_pages: str = "Отчет {pages} с."
    stats_books: str = "{books} кн."
    stats_figures: str = "{figures} рис."
    stats_tables: str = "{tables} табл."
    stats_sources: str = "{sources} источн."
    stats_appendices: str = "{appendices} прил."
    stats_separator: str = ", "
    stats_end: str = "."


@dataclass
class NirTermsSpec:
    """Термины, сокращения (``add_nir_terms`` / ``add_nir_abbreviations`` / ``add_nir_combined...``)."""

    terms_heading: str = "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ"
    terms_intro: str = "В настоящем отчете о НИР применяют следующие термины с соответствующими определениями."
    abbreviations_heading: str = "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ"
    abbreviations_intro: str = "В настоящем отчете о НИР применяют следующие сокращения и обозначения."
    combined_heading: str = "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ"
    combined_intro: str = (
        "В настоящем отчете о НИР применяют следующие термины с соответствующими определениями, "
        "сокращения и обозначения."
    )
    intro_style: str = _p("normal")  # type: ignore[assignment]
    entry_style: str = _p("no_indent")  # type: ignore[assignment]
    entry_template: str = "{key} {dash} {value}"
    strip_chars: str = ".;,"                 # завершающая пунктуация, снимаемая с определений
    table_headers: tuple[str, str] = ("Термин", "Определение")
    table_term_fraction: float = 0.32        # доля ширины графы «Термин»; round(body_width_mm * f, 1)


@dataclass
class NirSpec:
    """Структурные элементы отчёта о НИР."""

    defaults: NirDefaults = field(default_factory=NirDefaults)
    title_page: NirTitlePageSpec = field(default_factory=NirTitlePageSpec)
    executors: NirExecutorsSpec = field(default_factory=NirExecutorsSpec)
    abstract: NirAbstractSpec = field(default_factory=NirAbstractSpec)
    terms: NirTermsSpec = field(default_factory=NirTermsSpec)


# ======================================================================================
# Конвертация существующих документов (authoring/editor.py)
# ======================================================================================


@dataclass
class ConversionSpec:
    """Правила ``convert_to_preset`` и поиска заголовков."""

    no_toc_h1_titles: tuple[str, ...] = ("РЕФЕРАТ", "АННОТАЦИЯ", "СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ", "СПИСОК ИСПОЛНИТЕЛЕЙ")
    unnumbered_h1_titles: tuple[str, ...] = (
        "ВВЕДЕНИЕ",
        "ЗАКЛЮЧЕНИЕ",
        "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
        "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
        "ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
        "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
        "СПИСОК ЛИТЕРАТУРЫ",
    )
    title_strip_chars: str = ".:"             # rstrip перед сравнением с наборами заголовков
    heading_name_templates: tuple[str, ...] = ("Heading {n}", "Заголовок {n}")   # n = 1..9; плюс name стилей heading_n
    normal_style_names: tuple[str, ...] = ("Normal", "Обычный")   # имена «Обычного» стиля при поиске по стилю
    body_style_names: tuple[str, ...] = (
        "Normal",
        "Обычный",
        "Body Text",
        "Основной текст",
        "Normal (Web)",
        "Обычный (веб)",
    )
    body_target_style: str = _p("normal")  # type: ignore[assignment]
    list_style_map: dict[str, str] = field(
        default_factory=lambda: {
            "List Bullet": "list_dash",
            "Маркированный список": "list_dash",
            "List Number": "list_digit",
            "Нумерованный список": "list_digit",
        },
        metadata={"ref": "paragraph"},
    )
    keep_style_keys: tuple[str, ...] = _plist("no_indent", "point")   # считаются «своими» (только статистика)
    restyle_tables_format: str = _t("gost_table")  # type: ignore[assignment]
    restyle_header_style: str = _p("table_header")  # type: ignore[assignment]
    restyle_body_style: str = _p("table_body")  # type: ignore[assignment]


# ======================================================================================
# Разметка GWML (gostwriter.markup)
# ======================================================================================


@dataclass
class MarkupSpec:
    """Параметры разметки GWML: схема автонумерации и типографика. На XML ``add_*`` не влияет."""

    numbering: str = "continuous"     # "continuous" (1, 2, 3) | "by_section" (1.1, 1.2, 2.1)
    number_sep: str = "."             # разделитель в номере: "2.3", "А.1"
    typographic_dash: bool = True     # " -- " -> cfg.dash_char, "1--5" -> cfg.range_dash_char


# ======================================================================================
# Корневой объект elements
# ======================================================================================


@dataclass
class Elements:
    """Все спецификации элементов документа."""

    body_style: str = _p("normal")  # type: ignore[assignment]   # умолчание add_text/add_point
    headings: HeadingsSpec = field(default_factory=HeadingsSpec)
    lists: ListsSpec = field(default_factory=ListsSpec)
    table: TableSpec = field(default_factory=TableSpec)
    figure: FigureSpec = field(default_factory=FigureSpec)
    formula: FormulaSpec = field(default_factory=FormulaSpec)
    note: NoteSpec = field(default_factory=NoteSpec)
    example: ExampleSpec = field(default_factory=ExampleSpec)
    code: CodeBlockSpec = field(default_factory=CodeBlockSpec)
    appendix: AppendixSpec = field(default_factory=AppendixSpec)
    toc: TocSpec = field(default_factory=TocSpec)
    footnote: FootnoteSpec = field(default_factory=FootnoteSpec)
    callout: CalloutSpec = field(default_factory=CalloutSpec)
    nir: NirSpec = field(default_factory=NirSpec)
    conversion: ConversionSpec = field(default_factory=ConversionSpec)
    markup: MarkupSpec = field(default_factory=MarkupSpec)
