"""Общий костяк пресетов: всё, что одинаково у ГОСТ 7.32-2017 и ВКР (Дик, 2018), плюс хелперы для отличий.

Каждый стиль описан ПОЛНОСТЬЮ (как это делает текущий ``setup/styles.py``): значения ``_apply_para_props`` по умолчанию
(``bold=False``, ``left_cm=right_cm=0.0``, ``widow_control=True``, ``color="000000"`` ...) выписаны явно.

Стандарт-зависимые величины в костяке имеют нейтральные значения; каждый пресет обязан задать их сам
(см. ``set_h1``, ``set_toc_indents``, ``set_code_frame``, ``set_explication_*`` и ``styles.update`` в файлах пресетов):

* page.margins, header_footer.page_number / doc_code;
* heading_1 (прописные / по центру / абзацный отступ), table_header.bold, caption line_spacing
  (table_caption, figure_caption), note/example (кегль, bold, italic), formula (интервалы), code_block,
  explication, toc_1..4, appendix/appendix_title (прописные);
* elements: table.caption_align_to_table, table.continuation_italic, метки (letter_spaced), footnote.closing_paren,
  appendix (title_upper, status_run, title_run).

``finalize(cfg)`` пересобирает ПРОИЗВОДНЫЕ данные (встроенные Heading 1..9 из пользовательских заголовков, уровни нумерации
заголовков, порядок стилей) — вызывается в конце каждого билдера.
"""

from __future__ import annotations

import copy

from ...enums import (
    PARAGRAPH_STYLE_IDS,
    CHARACTER_STYLE_IDS,
    CharacterStyle,
    ParagraphStyle,
)
from ..basics import Basics
from ..doc_config import DocConfig
from ..elements import Elements
from ..numbering import NumberingDef, NumberingLevel, nested_indent_dxa
from ..page import HeaderFooterSpec, PageConfig, PageNumberSpec, WordSettings
from ..primitives import BorderLine, NumberingRef, ParaProps, RunProps, Tab
from ..styles import (
    CellMargins,
    CharacterStyleDef,
    ParagraphStyleDef,
    StyleSheet,
    TableBorders,
    TableFormat,
    nil_border,
)
from ..units import cm_to_dxa

# Порядок создания пользовательских стилей в styles.xml (как в текущем setup/styles.py)
_CUSTOM_ORDER = [
    "no_indent", "heading_1", "heading_2", "heading_3", "heading_4", "point", "heading_unnumbered", "heading_no_toc",
    "table_body", "table_header", "table_caption", "code_block", "list_dash", "list_alpha", "list_digit",
    "figure_caption", "figure", "formula", "explication", "note", "example", "bibliography",
    "appendix", "appendix_num", "appendix_status", "appendix_title", "header",
    "heading_5", "heading_6", "heading_7", "heading_8", "heading_9",
]
_BUILTIN_ORDER = (
    [f"builtin_heading_{i}" for i in range(1, 10)]
    + [f"toc_{i}" for i in range(1, 5)]
    + ["footnote_text"]
)


def _name(style: ParagraphStyle) -> tuple[str, str]:
    return style.value, PARAGRAPH_STYLE_IDS[style]


def _ps(
    b: Basics,
    name_id: tuple[str, str],
    *,
    base: str | None = "normal",
    next: str | None = None,
    font: str | None = None,
    size: float | None = None,
    bold: bool = False,
    italic: bool = False,
    caps: bool = False,
    align: str = "justify",
    first: float | None = 1.25,
    left: float | None = 0.0,
    right: float | None = 0.0,
    before: float = 0.0,
    after: float = 0.0,
    line: float = 1.5,
    keep_next: bool = False,
    keep_lines: bool = False,
    pbb: bool = False,
    suppress: bool = False,
    outline: int | None = None,
    numbering: NumberingRef | None = None,
    tabs: list[Tab] | None = None,
    shading: str | None = None,
    borders: dict | None = None,
    gallery: bool = True,
    priority: int = 10,
    builtin: bool = False,
) -> ParagraphStyleDef:
    """Полное определение абзацного стиля; умолчания = умолчания ``_apply_para_props``."""
    return ParagraphStyleDef(
        name=name_id[0],
        style_id=name_id[1],
        base=base,
        next=next,
        run=RunProps(
            font=font if font is not None else b.font_body,
            size_pt=size if size is not None else b.size_body_pt,
            bold=bold,
            italic=italic,
            all_caps=caps,
            color="000000",
            lang=b.language,
        ),
        para=ParaProps(
            align=align,  # type: ignore[arg-type]
            first_line_cm=first,
            left_cm=left,
            right_cm=right,
            space_before_pt=before,
            space_after_pt=after,
            line_spacing=line,
            keep_next=keep_next,
            keep_lines=keep_lines,
            page_break_before=pbb,
            widow_control=True,
            suppress_hyphens=suppress,
            outline_level=outline,
            tabs=tabs,
            borders=borders,
            shading=shading,
        ),
        numbering=numbering,
        gallery=gallery,
        priority=priority,
        builtin=builtin,
    )


def code_borders() -> dict[str, BorderLine]:
    """Рамка абзаца листинга: порядок записи сторон top, left, bottom, right; single / sz 4 / space 4 / B0B0B0."""
    return {side: BorderLine("single", 4, "B0B0B0", 4) for side in ("top", "left", "bottom", "right")}


def build_styles(b: Basics) -> StyleSheet:
    """Все стили костяка (стандарт-зависимые значения нейтральны — см. docstring модуля)."""
    ls = b.line_spacing
    fl = b.first_line_cm
    sheet = StyleSheet(
        doc_defaults=RunProps(font=b.font_body, size_pt=b.size_body_pt, color="000000", lang=b.language)
    )
    P = sheet.paragraph

    # 1. Normal
    P["normal"] = _ps(b, _name(ParagraphStyle.NORMAL), base=None, first=fl, line=ls, priority=1)

    # 2. пользовательские стили
    P["no_indent"] = _ps(b, _name(ParagraphStyle.NO_INDENT), next="normal", first=0.0, line=ls, priority=2)

    h_common = dict(next="normal", bold=True, keep_next=True, keep_lines=True, suppress=True, line=ls)
    P["heading_1"] = _ps(
        b, _name(ParagraphStyle.HEADING_1), **h_common, caps=False, align="left", first=fl,
        before=0.0, after=12.0, pbb=True, outline=0, numbering=NumberingRef("headings", 0), priority=3,
    )
    for lvl, pstyle, prio in ((2, ParagraphStyle.HEADING_2, 4), (3, ParagraphStyle.HEADING_3, 5), (4, ParagraphStyle.HEADING_4, 6)):
        P[f"heading_{lvl}"] = _ps(
            b, _name(pstyle), **h_common, caps=False, align="left", first=fl, before=12.0, after=12.0,
            pbb=False, outline=lvl - 1, numbering=NumberingRef("headings", lvl - 1), priority=prio,
        )
    P["point"] = _ps(
        b, _name(ParagraphStyle.POINT), base="heading_3", next="normal", first=fl, line=ls,
        outline=9, numbering=None, priority=7,
    )
    for key, pstyle, outline, prio in (
        ("heading_unnumbered", ParagraphStyle.HEADING_UNNUMBERED, 0, 8),
        ("heading_no_toc", ParagraphStyle.HEADING_NO_TOC, 9, 9),
    ):
        P[key] = _ps(
            b, _name(pstyle), **h_common, caps=True, align="center", first=0.0, before=0.0, after=12.0,
            pbb=True, outline=outline, numbering=None, priority=prio,
        )

    # Таблицы
    P["table_body"] = _ps(
        b, _name(ParagraphStyle.TABLE_BODY), next="self", size=b.size_small_pt, align="left", first=0.0,
        line=1.0, priority=10,
    )
    P["table_header"] = _ps(
        b, _name(ParagraphStyle.TABLE_HEADER), base="table_body", next="table_body", size=b.size_small_pt,
        bold=False, align="center", first=0.0, line=1.0, keep_next=True, suppress=True, priority=11,
    )
    P["table_caption"] = _ps(
        b, _name(ParagraphStyle.TABLE_CAPTION), next="table_body", align="left", first=0.0, before=12.0,
        after=6.0, line=ls, keep_next=True, keep_lines=True, suppress=True, priority=12,
    )

    # Код
    P["code_block"] = _ps(
        b, _name(ParagraphStyle.CODE_BLOCK), next="self", font=b.font_code, size=b.size_code_pt, align="left",
        first=0.0, left=0.0, right=0.0, line=1.0, keep_lines=True, suppress=True, shading=None, borders=None,
        priority=13,
    )

    # Перечисления (отступы задаёт нумерация: first/left/right = None)
    for key, pstyle, prio in (
        ("list_dash", ParagraphStyle.LIST_DASH, 15),
        ("list_alpha", ParagraphStyle.LIST_ALPHA, 16),
        ("list_digit", ParagraphStyle.LIST_DIGIT, 17),
    ):
        P[key] = _ps(
            b, _name(pstyle), next="self", first=None, left=None, right=None, line=ls,
            numbering=NumberingRef(key, 0), priority=prio,
        )

    # Рисунки
    P["figure_caption"] = _ps(
        b, _name(ParagraphStyle.FIGURE_CAPTION), next="normal", align="center", first=0.0, before=0.0,
        after=12.0, line=ls, keep_lines=True, suppress=True, priority=20,
    )
    P["figure"] = _ps(
        b, _name(ParagraphStyle.FIGURE), next="figure_caption", align="center", first=0.0, before=12.0,
        after=6.0, line=1.0, keep_next=True, priority=19,
    )

    # Формулы и экспликация
    P["formula"] = _ps(
        b, _name(ParagraphStyle.FORMULA), next="normal", align="left", first=0.0, line=ls, suppress=True,
        tabs=[Tab("center", "@body_center"), Tab("right", "@body_width")], priority=21,
    )
    P["explication"] = _ps(b, _name(ParagraphStyle.EXPLICATION), next="normal", line=ls, priority=22)

    # Примечание и пример
    P["note"] = _ps(
        b, _name(ParagraphStyle.NOTE), next="normal", first=fl, before=6.0, after=6.0, line=ls, priority=23,
    )
    P["example"] = _ps(
        b, _name(ParagraphStyle.EXAMPLE), next="normal", first=fl, before=3.0, after=3.0, line=ls, priority=24,
    )

    # Список источников
    P["bibliography"] = _ps(
        b, _name(ParagraphStyle.BIBLIOGRAPHY), next="self", first=fl, left=0.0, line=ls,
        numbering=NumberingRef("bibliography", 0), priority=25,
    )

    # Приложения
    P["appendix"] = _ps(
        b, _name(ParagraphStyle.APPENDIX), next="normal", bold=True, caps=True, align="center", first=0.0,
        before=0.0, after=12.0, line=1.2, keep_next=True, keep_lines=True, pbb=True, suppress=True, outline=0,
        priority=26,
    )
    P["appendix_num"] = _ps(
        b, _name(ParagraphStyle.APPENDIX_NUM), bold=True, caps=True, align="center", first=0.0, line=1.2,
        keep_next=True, pbb=True, suppress=True, priority=27,
    )
    P["appendix_status"] = _ps(
        b, _name(ParagraphStyle.APPENDIX_STATUS), italic=True, align="center", first=0.0, after=6.0, line=1.2,
        keep_next=True, suppress=True, priority=28,
    )
    P["appendix_title"] = _ps(
        b, _name(ParagraphStyle.APPENDIX_TITLE), next="normal", bold=True, caps=True, align="center", first=0.0,
        after=12.0, line=1.2, keep_next=True, suppress=True, priority=29,
    )

    # Колонтитул (кегль = кегль основного текста, как size_header_pt по умолчанию)
    P["header"] = _ps(
        b, _name(ParagraphStyle.HEADER), align="center", first=0.0, line=1.0, suppress=True, priority=30,
    )

    # Заголовки 5..9
    for offset, lvl in enumerate(range(5, 10)):
        pstyle = getattr(ParagraphStyle, f"HEADING_{lvl}")
        P[f"heading_{lvl}"] = _ps(
            b, _name(pstyle), **h_common, caps=False, align="left", first=fl, before=12.0, after=12.0,
            pbb=False, outline=lvl - 1, numbering=NumberingRef("headings", lvl - 1), priority=33 + offset,
        )

    # Встроенные toc 1..4 (отступы — set_toc_indents) и Footnote Text
    for idx in range(1, 5):
        P[f"toc_{idx}"] = _ps(
            b, (f"toc {idx}", f"toc{idx}"), align="left", first=0.0, left=0.0, before=0.0, after=2.0, line=1.15,
            keep_lines=True, suppress=True, tabs=[Tab("right", "@body_width", "dot")], gallery=False,
            priority=70 + idx, builtin=True,
        )
    P["footnote_text"] = _ps(
        b, ("Footnote Text", "FootnoteText"), size=b.size_small_pt, first=fl, line=1.0, gallery=False,
        priority=80, builtin=True,
    )

    # Символьные стили
    C = sheet.character
    C["inline_code"] = CharacterStyleDef(
        name=CharacterStyle.INLINE_CODE.value, style_id=CHARACTER_STYLE_IDS[CharacterStyle.INLINE_CODE],
        run=RunProps(font=b.font_code, size_pt=b.size_small_pt, color="000000"), priority=14,
    )
    C["letter_spaced"] = CharacterStyleDef(
        name=CharacterStyle.LETTER_SPACED.value, style_id=CHARACTER_STYLE_IDS[CharacterStyle.LETTER_SPACED],
        run=RunProps(color="000000", spacing_twips=30), priority=31,
    )
    C["term_bold"] = CharacterStyleDef(
        name=CharacterStyle.TERM_BOLD.value, style_id=CHARACTER_STYLE_IDS[CharacterStyle.TERM_BOLD],
        run=RunProps(color="000000", bold=True), priority=32,
    )

    # Форматы таблиц
    solid = lambda: BorderLine("single", 4, "000000", 0)  # noqa: E731
    sheet.table["gost_table"] = TableFormat(
        borders=TableBorders(solid(), solid(), solid(), solid(), solid(), solid()),
        cell_margins=CellMargins(top=45, bottom=45, left=90, right=90),
        cell_valign="center", repeat_header=True, cant_split_rows=True,
    )
    heavy = lambda: BorderLine("single", 6, "555555", 0)  # noqa: E731
    sheet.table["callout"] = TableFormat(
        borders=TableBorders(heavy(), heavy(), heavy(), heavy(), nil_border(), nil_border()),
        cell_margins=CellMargins(top=100, bottom=100, left=140, right=140),
        cell_valign=None, repeat_header=False, cant_split_rows=False,
    )
    for key, margins, valign in (
        ("nir_approval", CellMargins(top=0, bottom=0, left=0, right=0), None),
        ("nir_supervisors", CellMargins(top=20, bottom=60, left=20, right=20), "bottom"),
        ("nir_executors", CellMargins(top=40, bottom=80, left=20, right=20), "top"),
    ):
        sheet.table[key] = TableFormat(
            borders=TableBorders(*(nil_border() for _ in range(6))),
            cell_margins=margins, cell_valign=valign, repeat_header=False, cant_split_rows=False,  # type: ignore[arg-type]
        )

    return sheet


def build_numbering(b: Basics) -> dict[str, NumberingDef]:
    """Схемы нумерации; отступы вложенных списков уже раскрыты по режиму ZERO/STAIRCASE."""
    first_dxa = cm_to_dxa(b.first_line_cm)
    nested_dxa = cm_to_dxa(b.nested_list_cm)

    def heading_levels(style_key: str) -> list[NumberingLevel]:
        return [
            NumberingLevel(
                fmt="decimal", text=".".join(f"%{k + 1}" for k in range(lv + 1)), left_dxa=0,
                first_line_dxa=first_dxa, font=b.font_body, style=f"{style_key}_{lv + 1}", align="left",
            )
            for lv in range(9)
        ]

    def list_levels(fmt: str, text_of) -> list[NumberingLevel]:
        out = []
        for lv in range(3):
            left, first = nested_indent_dxa(first_dxa, nested_dxa, b.nested_list_mode, lv)
            out.append(NumberingLevel(
                fmt=fmt, text=text_of(lv), left_dxa=left, first_line_dxa=first, font=b.font_body, style=None,  # type: ignore[arg-type]
            ))
        return out

    return {
        "headings": NumberingDef(
            abstract_id=1, multilevel=True, levels=heading_levels("heading"),
            match_styles=["heading_1"], match_style_ids=["VkrH1"],
        ),
        "headings_builtin": NumberingDef(
            abstract_id=2, multilevel=True, levels=heading_levels("builtin_heading"),
            match_styles=["builtin_heading_1"], match_style_ids=[],
        ),
        "list_dash": NumberingDef(
            abstract_id=3, multilevel=True, levels=list_levels("bullet", lambda lv: b.dash.value),
            match_styles=["list_dash"], match_style_ids=["VkrListDash"],
        ),
        "list_alpha": NumberingDef(
            abstract_id=4, multilevel=True, levels=list_levels("russianLower", lambda lv: f"%{lv + 1})"),
            match_styles=["list_alpha"], match_style_ids=["VkrListAlpha"],
        ),
        "list_digit": NumberingDef(
            abstract_id=5, multilevel=True, levels=list_levels("decimal", lambda lv: f"%{lv + 1})"),
            match_styles=["list_digit"], match_style_ids=[],
        ),
        "bibliography": NumberingDef(
            abstract_id=7, multilevel=False,
            levels=[NumberingLevel(
                fmt="decimal", text="%1.", left_dxa=0, first_line_dxa=first_dxa, font=b.font_body,
                style="bibliography",
            )],
            match_styles=["bibliography"], match_style_ids=["VkrBib"],
        ),
    }


def build_elements(b: Basics) -> Elements:
    """Спецификации элементов с учётом Basics (шрифты/кегли); остальное — умолчания dataclass."""
    el = Elements()
    el.formula.omml_font = b.font_math
    el.formula.omml_size_half_points = round(b.size_body_pt * 2)
    el.toc.font = b.font_body
    el.toc.size_pt = b.size_body_pt
    el.footnote.font = b.font_body
    el.footnote.size_pt = b.size_small_pt
    el.callout.title_run = RunProps(bold=True, italic=True, size_pt=b.size_small_pt)
    run = RunProps(font=b.font_body, size_pt=b.size_body_pt)
    el.nir.title_page.approval_cell_run = copy.deepcopy(run)
    el.nir.title_page.supervisors_cell_run = copy.deepcopy(run)
    el.nir.executors.signature_caption_font = b.font_body
    return el


def base_config(name: str, basics: Basics | None = None, options: dict | None = None) -> DocConfig:
    """Собрать общий костяк ``DocConfig`` (стандарт-зависимые значения нейтральны, их задаёт пресет)."""
    b = copy.deepcopy(basics) if basics is not None else Basics()
    cfg = DocConfig(
        name=name,
        basics=b,
        page=PageConfig(),
        header_footer=HeaderFooterSpec(
            page_number=PageNumberSpec(where="top", font=b.font_body, size_pt=b.size_body_pt), doc_code=None
        ),
        word=WordSettings(),
        styles=build_styles(b),
        numbering=build_numbering(b),
        elements=build_elements(b),
        options=dict(options or {}),
    )
    finalize(cfg)
    return cfg


# ----------------------------------------------------------------------------------
# Хелперы для отличий стандартов
# ----------------------------------------------------------------------------------


def set_h1(cfg: DocConfig, *, all_caps: bool, center: bool, first_line_cm: float) -> None:
    """Оформление Заголовка 1 (и, через ``finalize``, встроенного Heading 1 и уровня 0 нумерации заголовков)."""
    cfg.styles.update(
        "heading_1",
        run={"all_caps": all_caps},
        para={"align": "center" if center else "left", "first_line_cm": first_line_cm},
    )


def set_toc_indents(cfg: DocConfig, *, hanging: bool) -> None:
    """Отступы toc 1..4: висячие (ГОСТ) или лесенка (ВКР)."""
    specs = (
        [(0.0, 0.0), (1.25, -0.75), (2.05, -1.05), (2.85, -1.35)]
        if hanging
        else [(0.0, 0.0), (0.5, 0.0), (1.0, 0.0), (1.5, 0.0)]
    )
    for idx, (left_cm, first_cm) in enumerate(specs, start=1):
        cfg.styles.update(f"toc_{idx}", para={"left_cm": left_cm, "first_line_cm": first_cm})


def set_code_frame(cfg: DocConfig, *, shading: str | None, borders: bool) -> None:
    """Заливка/рамка листинга; боковые отступы 0,35 см при наличии любого из них."""
    framed = bool(borders or shading)
    cfg.styles.update(
        "code_block",
        para={
            "shading": shading,
            "borders": code_borders() if borders else None,
            "left_cm": 0.35 if framed else 0.0,
            "right_cm": 0.35 if framed else 0.0,
        },
    )


def set_explication_tabs(
    cfg: DocConfig, *, start_cm: float, left_cm: float, tab_symbol_cm: float, tab_dash_cm: float
) -> None:
    """Экспликация ГОСТ: стиль с тремя табуляциями и висячим выступом; spec.mode = "tabs"."""
    cfg.styles.update(
        "explication",
        para={
            "left_cm": left_cm,
            "right_cm": 0.0,
            "first_line_cm": round(start_cm - left_cm, 4),
            "tabs": [Tab("left", tab_symbol_cm), Tab("left", tab_dash_cm), Tab("left", left_cm)],
        },
    )
    spec = cfg.elements.formula.explication
    spec.mode = "tabs"
    spec.after_symbol = "\t{dash}\t"
    spec.keep_with_next_rows = False
    spec.start_cm, spec.left_cm, spec.tab_symbol_cm, spec.tab_dash_cm = start_cm, left_cm, tab_symbol_cm, tab_dash_cm


def set_explication_dik(cfg: DocConfig, *, start_cm: float, left_cm: float, tab_symbol_cm: float, tab_dash_cm: float) -> None:
    """Экспликация ВКР (Дик): стиль без отступов/табуляций, динамические табуляции считает authoring; mode = "dik_dynamic"."""
    cfg.styles.update(
        "explication", para={"left_cm": None, "right_cm": None, "first_line_cm": None, "tabs": None}
    )
    spec = cfg.elements.formula.explication
    spec.mode = "dik_dynamic"
    spec.after_symbol = " {dash}\t"
    spec.keep_with_next_rows = True
    spec.start_cm, spec.left_cm, spec.tab_symbol_cm, spec.tab_dash_cm = start_cm, left_cm, tab_symbol_cm, tab_dash_cm


def set_appendix_caps(cfg: DocConfig, caps: bool) -> None:
    """Прописные в заголовке приложения: стили appendix / appendix_title, прописывание заголовка, формат статуса."""
    cfg.styles.update("appendix", run={"all_caps": caps})
    cfg.styles.update("appendix_title", run={"all_caps": caps})
    ap = cfg.elements.appendix
    ap.title_upper = caps
    ap.title_run = RunProps(bold=True, all_caps=caps)
    # ВКР: статус курсивом; ГОСТ 7.32-2017: прямой полужирный
    ap.status_run = RunProps(bold=not caps, italic=caps, all_caps=False)


def finalize(cfg: DocConfig) -> None:
    """Пересобрать производные данные: встроенные Heading 1..9 из пользовательских, нумерацию заголовков, порядок стилей."""
    sheet = cfg.styles
    b = cfg.basics
    for n in range(1, 10):
        key = f"builtin_heading_{n}"
        if key in sheet.paragraph:
            sheet.remove(key)
        sheet.derive(
            f"heading_{n}", key, name=f"Heading {n}", style_id=f"Heading{n}",
            builtin=True, gallery=False, priority=60 + n, numbering=NumberingRef("headings_builtin", n - 1),
        )
    sheet.reorder_paragraph(["normal", *_BUILTIN_ORDER, *_CUSTOM_ORDER])

    # уровни нумерации заголовков следуют за Заголовком 1 (выравнивание и абзацный отступ уровня 0)
    h1 = sheet.paragraph["heading_1"]
    jc = "center" if h1.para.align == "center" else "left"
    h1_first_dxa = cm_to_dxa(h1.para.first_line_cm or 0.0)
    first_dxa = cm_to_dxa(b.first_line_cm)
    for nkey in ("headings", "headings_builtin"):
        levels = cfg.numbering[nkey].levels
        levels[0].align = jc  # type: ignore[assignment]
        levels[0].first_line_dxa = h1_first_dxa
        for lvl in levels[1:]:
            lvl.first_line_dxa = first_dxa
