"""Специфические структурные элементы отчёта о НИР по ГОСТ 7.32-2017."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Sequence

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt

from ..enums import (
    GOST_LATIN_LETTERS_UPPER,
    GOST_RU_LETTERS_UPPER,
    ParagraphStyle,
)
from ..setup.styles import resolve_paragraph_style
from ..setup.xml_utils import set_table_borders, set_table_cell_margins, suppress_paragraph_hyphens
from ._context import unwrap_doc
from .tables import add_table
from .text import Span, add_heading, add_rich_runs, add_text

FORBIDDEN_RU_APPENDIX_LETTERS = frozenset("ЁЗЙОЧЪЫЬ")
FORBIDDEN_LATIN_APPENDIX_LETTERS = frozenset("IO")


def validate_appendix_code(code: str, *, allow_latin: bool = True, allow_digits: bool = True) -> str:
    """Проверить корректность обозначения приложения согласно п. 6.17.4 ГОСТ 7.32-2017."""
    c = code.strip()
    if not c:
        raise ValueError("Обозначение приложения не может быть пустым.")
    if c.isdigit():
        if not allow_digits:
            raise ValueError(f"Цифровые обозначения приложений отключены: {c!r}")
        return c
    upper = c.upper()
    if upper in FORBIDDEN_RU_APPENDIX_LETTERS:
        raise ValueError(
            f"Буква {upper!r} запрещена для обозначения приложений по п. 6.17.4 ГОСТ 7.32-2017 "
            "(исключены Ё, З, Й, О, Ч, Ъ, Ы, Ь)."
        )
    if upper in GOST_RU_LETTERS_UPPER:
        return upper
    if allow_latin and upper in GOST_LATIN_LETTERS_UPPER:
        return upper
    if upper in FORBIDDEN_LATIN_APPENDIX_LETTERS:
        raise ValueError(f"Латинская буква {upper!r} запрещена для приложений по п. 6.17.4 (исключены I, O).")
    raise ValueError(f"Некорректное обозначение приложения по п. 6.17.4: {code!r}")


def gost_appendix_code(index: int, *, latin: bool = False) -> str:
    """Получить допустимое обозначение приложения по порядковому индексу (0 -> А, ..., 25 -> 1)."""
    if index < 0:
        raise ValueError("Индекс приложения не может быть отрицательным.")
    alphabet = GOST_LATIN_LETTERS_UPPER if latin else GOST_RU_LETTERS_UPPER
    if index < len(alphabet):
        return alphabet[index]
    return str(index - len(alphabet) + 1)


@dataclass(frozen=True)
class ApprovalBlock:
    """Гриф согласования или утверждения отчёта о НИР (п. 6.10.1)."""

    label: str  # "СОГЛАСОВАНО" или "УТВЕРЖДАЮ"
    position_lines: Sequence[str]
    signer_name: str  # например, "И.О. Фамилия" или "А.А. Александров"
    date_str: str = "«___» ____________ 20___ г."
    signature_placeholder: str = "______________"


@dataclass(frozen=True)
class SupervisorEntry:
    """Строка подписи руководителя НИР (или единственного исполнителя по п. 5.2.2)."""

    role_and_title: str  # например, "Руководитель НИР,\nканд. техн. наук, доцент"
    name: str            # например, "И.О. Фамилия"
    signature_line: str = "______________"
    signature_caption: str = ""  # например, "подпись, дата"


@dataclass
class NirTitlePageData:
    """Реквизиты титульного листа отчёта о НИР по п. 5.1 и 6.10 ГОСТ 7.32-2017."""

    ministry: Sequence[str] = ()
    org_full_name: str = ""
    org_short_name: str = ""
    udk: str = ""
    nioktr_reg: str = ""
    ikrbs_reg: str = ""
    agreed_by: ApprovalBlock | None = None
    approved_by: ApprovalBlock | None = None
    nir_title: str = ""
    report_title: str = ""
    report_kind: str = "заключительный"  # "заключительный" или "промежуточный"
    stage_number: str | None = None      # например, "этап 2"
    program_cipher: str = ""
    book_number: int | None = None
    book_subtitle: str = ""              # например, "ПРИЛОЖЕНИЯ"
    supervisors: Sequence[SupervisorEntry] = field(default_factory=list)
    place: str = "Москва"
    year: int | str = 2026
    max_supervisors_first_page: int = 4


def _add_tp_para(doc, content, *, align=WD_ALIGN_PARAGRAPH.CENTER, sb=0.0, sa=0.0, ls=1.0, bold=False, all_caps=False):
    if isinstance(content, str):
        segs = [Span(content, bold=bold, all_caps=all_caps)]
    else:
        segs = content
    p = add_text(
        doc,
        segs,
        style=ParagraphStyle.NO_INDENT,
        align=align,
        space_before_pt=sb,
        space_after_pt=sa,
        line_spacing=ls,
        suppress_hyphens=True,
    )
    return p


def _fill_approval_cell(cell, doc, block: ApprovalBlock, font_name: str, size_pt: float) -> None:
    p = cell.paragraphs[0]
    p.style = resolve_paragraph_style(doc, ParagraphStyle.NO_INDENT)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    suppress_paragraph_hyphens(p, True)
    lines = [block.label.upper(), *block.position_lines, f"{block.signature_placeholder} {block.signer_name}", block.date_str]
    for idx, line in enumerate(lines):
        cur_p = p if idx == 0 else cell.add_paragraph(style=resolve_paragraph_style(doc, ParagraphStyle.NO_INDENT))
        cur_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cur_p.paragraph_format.line_spacing = 1.0
        cur_p.paragraph_format.space_before = Pt(0)
        cur_p.paragraph_format.space_after = Pt(1)
        suppress_paragraph_hyphens(cur_p, True)
        r = cur_p.add_run(line)
        r.font.name = font_name
        r.font.size = Pt(size_pt)


def _render_supervisors_table(doc, raw_doc, cfg, entries: Sequence[SupervisorEntry]):
    if not entries:
        return None
    w_total = cfg.body_width_mm
    widths = [w_total * 0.46, w_total * 0.28, w_total * 0.26]
    tbl = raw_doc.add_table(rows=len(entries), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(
        tbl,
        top=("nil", 0, "auto"),
        bottom=("nil", 0, "auto"),
        left=("nil", 0, "auto"),
        right=("nil", 0, "auto"),
        insideH=("nil", 0, "auto"),
        insideV=("nil", 0, "auto"),
    )
    set_table_cell_margins(tbl, top=20, bottom=60, left=20, right=20)
    no_indent_style = resolve_paragraph_style(raw_doc, ParagraphStyle.NO_INDENT)

    for ri, sup in enumerate(entries):
        row = tbl.rows[ri]
        vals = [sup.role_and_title, sup.signature_line, sup.name]
        for ci, val in enumerate(vals):
            cell = row.cells[ci]
            cell.width = Mm(widths[ci])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
            p = cell.paragraphs[0]
            p.style = no_indent_style
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER if ci == 1
                else (WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.LEFT)
            )
            suppress_paragraph_hyphens(p, True)
            r = p.add_run(val)
            r.font.name = cfg.font_body
            r.font.size = Pt(cfg.size_body_pt)
            if ci == 1 and sup.signature_caption:
                p_sub = cell.add_paragraph(style=no_indent_style)
                p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_sub.paragraph_format.line_spacing = 1.0
                p_sub.paragraph_format.space_before = Pt(0)
                p_sub.paragraph_format.space_after = Pt(0)
                r_sub = p_sub.add_run(sup.signature_caption)
                r_sub.font.name = cfg.font_body
                r_sub.font.size = Pt(10)
    return tbl


def add_nir_title_page(doc, data: NirTitlePageData) -> None:
    """Сформировать титульный лист отчёта о НИР согласно п. 5.1, 6.10 и Приложениям А, Г ГОСТ 7.32-2017."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)

    # 1. Ведомство + организация (полное ПРОПИСНЫМИ и сокращённое в скобках)
    for line in data.ministry:
        _add_tp_para(doc, line, align=WD_ALIGN_PARAGRAPH.CENTER, ls=1.0)
    if data.org_full_name:
        _add_tp_para(doc, data.org_full_name.upper(), align=WD_ALIGN_PARAGRAPH.CENTER, ls=1.0, all_caps=True)
    if data.org_short_name:
        short = data.org_short_name.upper()
        if not (short.startswith("(") and short.endswith(")")):
            short = f"({short})"
        _add_tp_para(doc, short, align=WD_ALIGN_PARAGRAPH.CENTER, ls=1.0, all_caps=True)

    # 2. Индекс УДК и регистрационные номера (отступ 2 межстрочных интервала от организации)
    id_lines = []
    if data.udk:
        id_lines.append(f"УДК {data.udk}")
    if data.nioktr_reg or data.udk:
        id_lines.append(f"Рег. № НИОКТР {data.nioktr_reg}".rstrip())
    if data.ikrbs_reg or data.udk:
        id_lines.append(f"Рег. № ИКРБС {data.ikrbs_reg}".rstrip())

    for idx, line in enumerate(id_lines):
        _add_tp_para(doc, line, align=WD_ALIGN_PARAGRAPH.LEFT, sb=24 if idx == 0 else 0, ls=1.0)

    # 3. Грифы СОГЛАСОВАНО (слева) и УТВЕРЖДАЮ (справа) — через 2 интервала
    if data.agreed_by or data.approved_by:
        _add_tp_para(doc, "", sb=16, sa=0, ls=1.0)
        tbl_apr = raw_doc.add_table(rows=1, cols=2)
        tbl_apr.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_apr.autofit = False
        set_table_borders(
            tbl_apr,
            top=("nil", 0, "auto"),
            bottom=("nil", 0, "auto"),
            left=("nil", 0, "auto"),
            right=("nil", 0, "auto"),
            insideH=("nil", 0, "auto"),
            insideV=("nil", 0, "auto"),
        )
        set_table_cell_margins(tbl_apr, top=0, bottom=0, left=0, right=0)
        half_w = cfg.body_width_mm / 2.0
        tbl_apr.cell(0, 0).width = Mm(half_w)
        tbl_apr.cell(0, 1).width = Mm(half_w)
        if data.agreed_by:
            _fill_approval_cell(tbl_apr.cell(0, 0), raw_doc, data.agreed_by, cfg.font_body, cfg.size_body_pt)
        if data.approved_by:
            _fill_approval_cell(tbl_apr.cell(0, 1), raw_doc, data.approved_by, cfg.font_body, cfg.size_body_pt)

    # 4. Вид документа: ОТЧЕТ / О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ (через 2 интервала)
    _add_tp_para(doc, "ОТЧЕТ", sb=26, sa=0, ls=1.0, all_caps=True)
    _add_tp_para(doc, "О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ", sb=0, sa=14, ls=1.0, all_caps=True)

    # 5. Наименование НИР и наименование отчёта (п. 6.10.1)
    nir_clean = data.nir_title.strip()
    rep_clean = data.report_title.strip()
    if nir_clean and rep_clean and nir_clean.lower() != rep_clean.lower():
        _add_tp_para(doc, nir_clean, sb=4, sa=2, ls=1.0)
        _add_tp_para(doc, "по теме:", sb=0, sa=2, ls=1.0)
        _add_tp_para(doc, rep_clean.upper(), sb=0, sa=2, ls=1.0, all_caps=True)
    else:
        single_title = (rep_clean or nir_clean).upper()
        if single_title:
            _add_tp_para(doc, single_title, sb=4, sa=2, ls=1.0, all_caps=True)

    # 6. Вид отчёта и номер этапа
    if data.report_kind:
        kind_inner = data.report_kind.strip().lower()
        if data.stage_number:
            kind_inner = f"{kind_inner}, {data.stage_number.strip().lower()}"
        _add_tp_para(doc, f"({kind_inner})", sb=0, sa=10, ls=1.0)

    # 7. Шифр программы и номер книги
    if data.program_cipher:
        _add_tp_para(doc, data.program_cipher, sb=4, sa=4, ls=1.0)
    if data.book_number is not None:
        _add_tp_para(doc, f"Книга {data.book_number}", sb=2, sa=4, ls=1.0)
    if data.book_subtitle:
        _add_tp_para(doc, data.book_subtitle.upper(), sb=4, sa=6, ls=1.0, all_caps=True)

    # 8. Подписи руководителя НИР (с поддержкой переноса на продолжение титульного листа)
    sups = list(data.supervisors)
    limit = max(1, data.max_supervisors_first_page)
    first_page_sups = sups[:limit]
    overflow_sups = sups[limit:]

    if first_page_sups:
        _add_tp_para(doc, "", sb=24, sa=0, ls=1.0)
        _render_supervisors_table(doc, raw_doc, cfg, first_page_sups)

    if overflow_sups:
        _add_tp_para(doc, "Продолжение на следующем листе", align=WD_ALIGN_PARAGRAPH.RIGHT, sb=12, sa=12, ls=1.0)

    # 9. Место и год (строго в нижней части 1-й страницы титульного листа)
    if data.place or data.year:
        _add_tp_para(doc, f"{data.place} {data.year}".strip(), align=WD_ALIGN_PARAGRAPH.CENTER, sb=36, sa=0, ls=1.0)

    if overflow_sups:
        raw_doc.add_page_break()
        _add_tp_para(doc, "Продолжение титульного листа", align=WD_ALIGN_PARAGRAPH.RIGHT, sb=0, sa=20, ls=1.0)
        _render_supervisors_table(doc, raw_doc, cfg, overflow_sups)


@dataclass(frozen=True)
class ExecutorEntry:
    """Строка сведений об исполнителе для элемента СПИСОК ИСПОЛНИТЕЛЕЙ (п. 6.11, Прил. Б)."""

    position_and_degree: str
    name: str
    sections_note: str = ""  # например, "(раздел 1, 2)" или "раздел 1, 2"
    signature_caption: str = "подпись, дата"


@dataclass(frozen=True)
class ExecutorGroup:
    """Секция исполнителей (например, под названием организации или подзаголовком 'Исполнители:')."""

    heading: str
    entries: Sequence[ExecutorEntry]


def add_executors_list(
    doc,
    groups: Sequence[ExecutorGroup | ExecutorEntry],
    *,
    heading: str = "СПИСОК ИСПОЛНИТЕЛЕЙ",
    in_toc: bool = False,
) -> None:
    """Сформировать структурный элемент СПИСОК ИСПОЛНИТЕЛЕЙ по п. 5.2, 6.11 и Приложению Б ГОСТ 7.32-2017."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    add_heading(doc, heading, level=1, numbered=False, in_toc=in_toc)

    no_indent = resolve_paragraph_style(raw_doc, ParagraphStyle.NO_INDENT)
    w_total = cfg.body_width_mm
    widths = [w_total * 0.43, w_total * 0.30, w_total * 0.27]

    # Нормализуем вход в список групп
    normalized: list[ExecutorGroup] = []
    flat_buf: list[ExecutorEntry] = []
    for item in groups:
        if isinstance(item, ExecutorEntry):
            flat_buf.append(item)
        else:
            if flat_buf:
                normalized.append(ExecutorGroup("", flat_buf))
                flat_buf = []
            normalized.append(item)
    if flat_buf:
        normalized.append(ExecutorGroup("", flat_buf))

    for grp in normalized:
        if grp.heading:
            add_text(
                doc,
                grp.heading,
                style=ParagraphStyle.NO_INDENT,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                space_before_pt=8,
                space_after_pt=4,
                line_spacing=1.0,
                keep_with_next=True,
                suppress_hyphens=True,
            )
        if not grp.entries:
            continue
        tbl = raw_doc.add_table(rows=len(grp.entries), cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        set_table_borders(
            tbl,
            top=("nil", 0, "auto"),
            bottom=("nil", 0, "auto"),
            left=("nil", 0, "auto"),
            right=("nil", 0, "auto"),
            insideH=("nil", 0, "auto"),
            insideV=("nil", 0, "auto"),
        )
        set_table_cell_margins(tbl, top=40, bottom=80, left=20, right=20)

        for ri, ent in enumerate(grp.entries):
            row = tbl.rows[ri]
            # Левая ячейка: должность, степень, звание
            c0 = row.cells[0]
            c0.width = Mm(widths[0])
            c0.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            p0 = c0.paragraphs[0]
            p0.style = no_indent
            p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p0.paragraph_format.line_spacing = 1.0
            p0.paragraph_format.space_after = Pt(0)
            suppress_paragraph_hyphens(p0, True)
            p0.add_run(ent.position_and_degree)

            # Средняя ячейка: линия подписи + подпись, дата
            c1 = row.cells[1]
            c1.width = Mm(widths[1])
            c1.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            p1 = c1.paragraphs[0]
            p1.style = no_indent
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p1.paragraph_format.line_spacing = 1.0
            p1.paragraph_format.space_after = Pt(0)
            p1.add_run("______________")
            if ent.signature_caption:
                p1_sub = c1.add_paragraph(style=no_indent)
                p1_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p1_sub.paragraph_format.line_spacing = 1.0
                p1_sub.paragraph_format.space_after = Pt(0)
                r_sub = p1_sub.add_run(ent.signature_caption)
                r_sub.font.name = cfg.font_body
                r_sub.font.size = Pt(10)

            # Правая ячейка: И.О. Фамилия + (раздел ...)
            c2 = row.cells[2]
            c2.width = Mm(widths[2])
            c2.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            p2 = c2.paragraphs[0]
            p2.style = no_indent
            p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p2.paragraph_format.line_spacing = 1.0
            p2.paragraph_format.space_after = Pt(0)
            suppress_paragraph_hyphens(p2, True)
            p2.add_run(ent.name)
            if ent.sections_note:
                sec_txt = ent.sections_note.strip()
                if not (sec_txt.startswith("(") and sec_txt.endswith(")")):
                    sec_txt = f"({sec_txt})"
                p2_sec = c2.add_paragraph(style=no_indent)
                p2_sec.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p2_sec.paragraph_format.line_spacing = 1.0
                p2_sec.paragraph_format.space_after = Pt(0)
                p2_sec.add_run(sec_txt)


@dataclass(frozen=True)
class NirAbstractData:
    """Данные структурного элемента РЕФЕРАТ (п. 5.3, п. 6.12, Приложение В ГОСТ 7.32-2017)."""

    keywords: Sequence[str]
    paragraphs: Sequence[str]
    pages: int = 0
    books: int = 1
    figures: int = 0
    tables: int = 0
    sources: int = 0
    appendices: int = 0
    stats_line: str | None = None


def add_nir_abstract(
    doc,
    data: NirAbstractData,
    *,
    heading: str = "РЕФЕРАТ",
    in_toc: bool = False,
) -> None:
    """Сформировать РЕФЕРАТ строго по п. 5.3 и п. 6.12 ГОСТ 7.32-2017."""
    add_heading(doc, heading, level=1, numbered=False, in_toc=in_toc)

    # 1. Сведения об объёме (с абзацного отступа 1.25 см, через запятые)
    if data.stats_line:
        stats = data.stats_line
    else:
        parts = [f"Отчет {data.pages} с."]
        if data.books:
            parts.append(f"{data.books} кн.")
        parts.append(f"{data.figures} рис.")
        parts.append(f"{data.tables} табл.")
        parts.append(f"{data.sources} источн.")
        parts.append(f"{data.appendices} прил.")
        joined = ", ".join(parts)
        stats = joined if joined.endswith(".") else f"{joined}."
    add_text(doc, stats, style=ParagraphStyle.NORMAL)

    # 2. Ключевые слова (5–15, ПРОПИСНЫМИ, без абзацного отступа, без переносов, БЕЗ точки в конце)
    kw_str = ", ".join(k.strip().upper().rstrip(".") for k in data.keywords if k.strip())
    add_text(
        doc,
        kw_str,
        style=ParagraphStyle.NO_INDENT,
        suppress_hyphens=True,
    )

    # 3. Текст реферата (с абзацного отступа, без пустых строк)
    for para in data.paragraphs:
        add_text(doc, para, style=ParagraphStyle.NORMAL)


def _strip_end_punct(text: str) -> str:
    return text.strip().rstrip(".;,")


def add_nir_terms(
    doc,
    items: Sequence[tuple[str, str]],
    *,
    heading: str = "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
    intro: str = "В настоящем отчете о НИР применяют следующие термины с соответствующими определениями.",
    as_table: bool = False,
    sort_alphabetically: bool = True,
    in_toc: bool = True,
    strip_trailing_punct: bool = True,
) -> None:
    """
    Сформировать структурный элемент ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ по п. 5.5 и п. 6.14 ГОСТ 7.32-2017:
    - столбцом без абзацного отступа, по алфавиту, без знаков препинания в конце строки;
    - либо двухколоночной таблицей (as_table=True).
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    add_heading(doc, heading, level=1, numbered=False, in_toc=in_toc)
    if intro:
        add_text(doc, intro, style=ParagraphStyle.NORMAL)

    rows = list(items)
    if sort_alphabetically:
        rows.sort(key=lambda pair: pair[0].strip().lower())

    if as_table:
        clean_rows = [
            [_strip_end_punct(term) if strip_trailing_punct else term, _strip_end_punct(defn) if strip_trailing_punct else defn]
            for term, defn in rows
        ]
        w_term = round(cfg.body_width_mm * 0.32, 1)
        w_def = round(cfg.body_width_mm - w_term, 1)
        add_table(doc, [["Термин", "Определение"]], clean_rows, [w_term, w_def])
        return

    dash = cfg.dash_char
    for term, defn in rows:
        t_clean = term.strip()
        d_clean = _strip_end_punct(defn) if strip_trailing_punct else defn.strip()
        add_text(doc, f"{t_clean} {dash} {d_clean}", style=ParagraphStyle.NO_INDENT)


def add_nir_abbreviations(
    doc,
    items: Sequence[tuple[str, str]],
    *,
    heading: str = "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
    intro: str = "В настоящем отчете о НИР применяют следующие сокращения и обозначения.",
    sort_alphabetically: bool = True,
    in_toc: bool = True,
    strip_trailing_punct: bool = True,
) -> None:
    """
    Сформировать элемент ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ по п. 5.6 и п. 6.15 ГОСТ 7.32-2017:
    без абзацного отступа, в алфавитном порядке, без знаков препинания в конце строки.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    add_heading(doc, heading, level=1, numbered=False, in_toc=in_toc)
    if intro:
        add_text(doc, intro, style=ParagraphStyle.NORMAL)

    rows = list(items)
    if sort_alphabetically:
        rows.sort(key=lambda pair: pair[0].strip().lower())

    dash = cfg.dash_char
    for abbr, desc in rows:
        a_clean = abbr.strip()
        d_clean = _strip_end_punct(desc) if strip_trailing_punct else desc.strip()
        add_text(doc, f"{a_clean} {dash} {d_clean}", style=ParagraphStyle.NO_INDENT)


def add_nir_combined_terms_and_abbreviations(
    doc,
    terms: Sequence[tuple[str, str]],
    abbreviations: Sequence[tuple[str, str]],
    *,
    heading: str = "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
    intro: str = "В настоящем отчете о НИР применяют следующие термины с соответствующими определениями, сокращения и обозначения.",
    sort_alphabetically: bool = True,
    in_toc: bool = True,
) -> None:
    """Сформировать объединённый структурный элемент по допуску п. 5.6.2 ГОСТ 7.32-2017."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    add_heading(doc, heading, level=1, numbered=False, in_toc=in_toc)
    if intro:
        add_text(doc, intro, style=ParagraphStyle.NORMAL)

    merged = list(terms) + list(abbreviations)
    if sort_alphabetically:
        merged.sort(key=lambda pair: pair[0].strip().lower())

    dash = cfg.dash_char
    for key, val in merged:
        add_text(doc, f"{key.strip()} {dash} {_strip_end_punct(val)}", style=ParagraphStyle.NO_INDENT)
