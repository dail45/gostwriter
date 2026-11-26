"""Специфические структурные элементы отчёта о НИР по ГОСТ 7.32-2017."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Sequence

from docx.shared import Mm, Pt

from ..config.elements import NirDefaults
from ..config.primitives import RunProps
from ..enums import (
    GOST_LATIN_LETTERS_UPPER,
    GOST_RU_LETTERS_UPPER,
)
from ..setup.styles import resolve_paragraph_style
from ..setup.xml_utils import suppress_paragraph_hyphens
from ._context import unwrap_doc
from ._util import (
    UNSET,
    apply_cell_valign,
    apply_table_format,
    format_kwargs,
    to_wd_align,
)
from .tables import add_table
from .text import Span, add_heading, add_text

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
    """Гриф согласования или утверждения отчёта о НИР (п. 6.10.1).

    ``date_str`` / ``signature_placeholder``: None — ``cfg.elements.nir.defaults``.
    """

    label: str  # "СОГЛАСОВАНО" или "УТВЕРЖДАЮ"
    position_lines: Sequence[str]
    signer_name: str  # например, "И.О. Фамилия" или "А.А. Александров"
    date_str: str | None = None
    signature_placeholder: str | None = None


@dataclass(frozen=True)
class SupervisorEntry:
    """Строка подписи руководителя НИР (или единственного исполнителя по п. 5.2.2).

    ``signature_line``: None — ``cfg.elements.nir.defaults.signature_line``.
    """

    role_and_title: str  # например, "Руководитель НИР,\nканд. техн. наук, доцент"
    name: str            # например, "И.О. Фамилия"
    signature_line: str | None = None
    signature_caption: str = ""  # например, "подпись, дата"


@dataclass
class NirTitlePageData:
    """Реквизиты титульного листа отчёта о НИР по п. 5.1 и 6.10 ГОСТ 7.32-2017.

    ``report_kind`` / ``place`` / ``year`` / ``max_supervisors_first_page``: None — ``cfg.elements.nir.defaults``.
    """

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
    report_kind: str | None = None       # "заключительный" или "промежуточный"
    stage_number: str | None = None      # например, "этап 2"
    program_cipher: str = ""
    book_number: int | None = None
    book_subtitle: str = ""              # например, "ПРИЛОЖЕНИЯ"
    supervisors: Sequence[SupervisorEntry] = field(default_factory=list)
    place: str | None = None
    year: int | str | None = None
    max_supervisors_first_page: int | None = None


def _add_tp_para(doc, spec, fmt, content, *, bold=False, all_caps=False):
    """Абзац титульного листа: стиль ``title_page.style`` + ``DirectFormat`` из спецификации."""
    if isinstance(content, str):
        segs = [Span(content, bold=bold, all_caps=all_caps)]
    else:
        segs = content
    return add_text(doc, segs, style=spec.style, **format_kwargs(fmt))


def _format_cell_paragraph(p, doc, cfg, style_key, *, align, line_spacing, space_before=None, space_after, suppress):
    """Прямое форматирование абзаца ячейки (стиль, выравнивание, интервалы, перенос слов)."""
    p.style = resolve_paragraph_style(doc, style_key, cfg)
    p.alignment = to_wd_align(align)
    p.paragraph_format.line_spacing = line_spacing
    if space_before is not None:
        p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if suppress:
        suppress_paragraph_hyphens(p, True)


def _styled_run(p, text: str, run_props: RunProps, *, size_pt: float | None = None):
    """Run с шрифтом / кеглем из ``RunProps`` (``size_pt`` — подмена кегля)."""
    r = p.add_run(text)
    if run_props.font is not None:
        r.font.name = run_props.font
    size = size_pt if size_pt is not None else run_props.size_pt
    if size is not None:
        r.font.size = Pt(size)
    return r


def _fill_approval_cell(cell, doc, cfg, block: ApprovalBlock, defaults: NirDefaults) -> None:
    tp = cfg.elements.nir.title_page
    signature = block.signature_placeholder if block.signature_placeholder is not None else defaults.signature_placeholder
    date_str = block.date_str if block.date_str is not None else defaults.approval_date
    p = cell.paragraphs[0]
    _format_cell_paragraph(
        p, doc, cfg, tp.style,
        align=tp.approval_align,
        line_spacing=tp.approval_line_spacing,
        space_before=tp.approval_space_before_pt,
        space_after=tp.approval_space_after_first_pt,
        suppress=True,
    )
    lines = [block.label.upper(), *block.position_lines, f"{signature} {block.signer_name}", date_str]
    for idx, line in enumerate(lines):
        if idx == 0:
            cur_p = p
        else:
            cur_p = cell.add_paragraph(style=resolve_paragraph_style(doc, tp.style, cfg))
        _format_cell_paragraph(
            cur_p, doc, cfg, tp.style,
            align=tp.approval_align,
            line_spacing=tp.approval_line_spacing,
            space_before=tp.approval_space_before_pt,
            space_after=tp.approval_space_after_pt,
            suppress=True,
        )
        _styled_run(cur_p, line, tp.approval_cell_run)


def _render_supervisors_table(doc, raw_doc, cfg, entries: Sequence[SupervisorEntry], defaults: NirDefaults):
    if not entries:
        return None
    tp = cfg.elements.nir.title_page
    fmt = cfg.styles.table[tp.supervisors_format]
    w_total = cfg.body_width_mm
    widths = [w_total * f for f in tp.supervisors_fractions]
    tbl = raw_doc.add_table(rows=len(entries), cols=3)
    apply_table_format(tbl, fmt)

    for ri, sup in enumerate(entries):
        row = tbl.rows[ri]
        signature_line = sup.signature_line if sup.signature_line is not None else defaults.signature_line
        vals = [sup.role_and_title, signature_line, sup.name]
        for ci, val in enumerate(vals):
            cell = row.cells[ci]
            cell.width = Mm(widths[ci])
            apply_cell_valign(cell, fmt)
            p = cell.paragraphs[0]
            _format_cell_paragraph(
                p, raw_doc, cfg, tp.style,
                align=tp.supervisors_aligns[ci],
                line_spacing=tp.supervisors_line_spacing,
                space_before=tp.supervisors_space_before_pt,
                space_after=tp.supervisors_space_after_pt,
                suppress=True,
            )
            _styled_run(p, val, tp.supervisors_cell_run)
            if ci == 1 and sup.signature_caption:
                p_sub = cell.add_paragraph(style=resolve_paragraph_style(raw_doc, tp.style, cfg))
                p_sub.alignment = to_wd_align(tp.supervisors_aligns[1])
                p_sub.paragraph_format.line_spacing = tp.supervisors_line_spacing
                p_sub.paragraph_format.space_before = Pt(tp.supervisors_space_before_pt)
                p_sub.paragraph_format.space_after = Pt(tp.supervisors_space_after_pt)
                _styled_run(
                    p_sub, sup.signature_caption, tp.supervisors_cell_run,
                    size_pt=tp.supervisors_signature_caption_size_pt,
                )
    return tbl


def _wrapped(text: str, template: str, placeholder: str) -> str:
    """Обернуть ``text`` шаблоном (например, скобками), если он ещё не обёрнут."""
    head, _sep, tail = template.partition("{" + placeholder + "}")
    if text.startswith(head) and text.endswith(tail):
        return text
    return template.format(**{placeholder: text})


def add_nir_title_page(doc, data: NirTitlePageData) -> None:
    """Сформировать титульный лист отчёта о НИР согласно п. 5.1, 6.10 и Приложениям А, Г ГОСТ 7.32-2017."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    tp = cfg.elements.nir.title_page
    defaults = cfg.elements.nir.defaults
    report_kind = data.report_kind if data.report_kind is not None else defaults.report_kind
    place = data.place if data.place is not None else defaults.place
    year = data.year if data.year is not None else defaults.year
    max_sups = (
        data.max_supervisors_first_page
        if data.max_supervisors_first_page is not None
        else defaults.max_supervisors_first_page
    )

    # 1. Ведомство + организация (полное ПРОПИСНЫМИ и сокращённое в скобках)
    for line in data.ministry:
        _add_tp_para(doc, tp, tp.ministry, line)
    if data.org_full_name:
        _add_tp_para(doc, tp, tp.org_full, data.org_full_name.upper(), all_caps=True)
    if data.org_short_name:
        short = _wrapped(data.org_short_name.upper(), tp.org_short_template, "short")
        _add_tp_para(doc, tp, tp.org_short, short, all_caps=True)

    # 2. Индекс УДК и регистрационные номера (отступ 2 межстрочных интервала от организации)
    id_lines = []
    if data.udk:
        id_lines.append(tp.udk_template.format(udk=data.udk))
    if data.nioktr_reg or data.udk:
        id_lines.append(tp.nioktr_template.format(value=data.nioktr_reg).rstrip())
    if data.ikrbs_reg or data.udk:
        id_lines.append(tp.ikrbs_template.format(value=data.ikrbs_reg).rstrip())

    for idx, line in enumerate(id_lines):
        _add_tp_para(doc, tp, tp.id_first if idx == 0 else tp.id_next, line)

    # 3. Грифы СОГЛАСОВАНО (слева) и УТВЕРЖДАЮ (справа) — через 2 интервала
    if data.agreed_by or data.approved_by:
        _add_tp_para(doc, tp, tp.approval_spacer, "")
        fmt_apr = cfg.styles.table[tp.approval_format]
        tbl_apr = raw_doc.add_table(rows=1, cols=2)
        apply_table_format(tbl_apr, fmt_apr)
        for ci, fraction in enumerate(tp.approval_fractions):
            tbl_apr.cell(0, ci).width = Mm(cfg.body_width_mm * fraction)
        if data.agreed_by:
            _fill_approval_cell(tbl_apr.cell(0, 0), raw_doc, cfg, data.agreed_by, defaults)
        if data.approved_by:
            _fill_approval_cell(tbl_apr.cell(0, 1), raw_doc, cfg, data.approved_by, defaults)

    # 4. Вид документа: ОТЧЕТ / О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ (через 2 интервала)
    _add_tp_para(doc, tp, tp.doc_kind, tp.doc_kind_text, all_caps=True)
    _add_tp_para(doc, tp, tp.doc_kind_2, tp.doc_kind_text_2, all_caps=True)

    # 5. Наименование НИР и наименование отчёта (п. 6.10.1)
    nir_clean = data.nir_title.strip()
    rep_clean = data.report_title.strip()
    if nir_clean and rep_clean and nir_clean.lower() != rep_clean.lower():
        _add_tp_para(doc, tp, tp.title_nir, nir_clean)
        _add_tp_para(doc, tp, tp.by_topic, tp.by_topic_text)
        _add_tp_para(doc, tp, tp.title_report, rep_clean.upper(), all_caps=True)
    else:
        single_title = (rep_clean or nir_clean).upper()
        if single_title:
            _add_tp_para(doc, tp, tp.title_single, single_title, all_caps=True)

    # 6. Вид отчёта и номер этапа
    if report_kind:
        kind_inner = report_kind.strip().lower()
        if data.stage_number:
            kind_inner = tp.stage_template.format(kind=kind_inner, stage=data.stage_number.strip().lower())
        _add_tp_para(doc, tp, tp.report_kind, tp.report_kind_template.format(kind=kind_inner))

    # 7. Шифр программы и номер книги
    if data.program_cipher:
        _add_tp_para(doc, tp, tp.program_cipher, data.program_cipher)
    if data.book_number is not None:
        _add_tp_para(doc, tp, tp.book_number, tp.book_template.format(n=data.book_number))
    if data.book_subtitle:
        _add_tp_para(doc, tp, tp.book_subtitle, data.book_subtitle.upper(), all_caps=True)

    # 8. Подписи руководителя НИР (с поддержкой переноса на продолжение титульного листа)
    sups = list(data.supervisors)
    limit = max(1, max_sups)
    first_page_sups = sups[:limit]
    overflow_sups = sups[limit:]

    if first_page_sups:
        _add_tp_para(doc, tp, tp.supervisors_spacer, "")
        _render_supervisors_table(doc, raw_doc, cfg, first_page_sups, defaults)

    if overflow_sups:
        _add_tp_para(doc, tp, tp.overflow_note, tp.overflow_note_text)

    # 9. Место и год (строго в нижней части 1-й страницы титульного листа)
    if place or year:
        _add_tp_para(doc, tp, tp.place_year, tp.place_year_template.format(place=place, year=year).strip())

    if overflow_sups:
        raw_doc.add_page_break()
        _add_tp_para(doc, tp, tp.continuation_title, tp.continuation_text)
        _render_supervisors_table(doc, raw_doc, cfg, overflow_sups, defaults)


@dataclass(frozen=True)
class ExecutorEntry:
    """Строка сведений об исполнителе для элемента СПИСОК ИСПОЛНИТЕЛЕЙ (п. 6.11, Прил. Б).

    ``signature_caption``: None — ``cfg.elements.nir.defaults.executor_signature_caption``; пустая строка — без подписи.
    """

    position_and_degree: str
    name: str
    sections_note: str = ""  # например, "(раздел 1, 2)" или "раздел 1, 2"
    signature_caption: str | None = None


@dataclass(frozen=True)
class ExecutorGroup:
    """Секция исполнителей (например, под названием организации или подзаголовком 'Исполнители:')."""

    heading: str
    entries: Sequence[ExecutorEntry]


def add_executors_list(
    doc,
    groups: Sequence[ExecutorGroup | ExecutorEntry],
    *,
    heading: str | None = None,
    in_toc: bool = False,
) -> None:
    """Сформировать структурный элемент СПИСОК ИСПОЛНИТЕЛЕЙ по п. 5.2, 6.11 и Приложению Б ГОСТ 7.32-2017."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.nir.executors
    defaults = cfg.elements.nir.defaults
    fmt = cfg.styles.table[spec.table_format]
    add_heading(doc, heading if heading is not None else spec.heading, level=1, numbered=False, in_toc=in_toc)

    no_indent = resolve_paragraph_style(raw_doc, spec.style, cfg)
    w_total = cfg.body_width_mm
    widths = [w_total * f for f in spec.fractions]
    line_spacing = spec.cell_line_spacing
    space_after = Pt(spec.cell_space_after_pt)
    sig_font = spec.signature_caption_font
    cell_aligns = [to_wd_align(a) for a in spec.aligns]

    def _setup_par(p, col: int) -> None:
        p.style = no_indent
        p.alignment = cell_aligns[col]
        p.paragraph_format.line_spacing = line_spacing
        p.paragraph_format.space_after = space_after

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
            add_text(doc, grp.heading, style=spec.style, **format_kwargs(spec.group_heading_format))
        if not grp.entries:
            continue
        tbl = raw_doc.add_table(rows=len(grp.entries), cols=3)
        apply_table_format(tbl, fmt)

        for ri, ent in enumerate(grp.entries):
            row = tbl.rows[ri]
            # Левая ячейка: должность, степень, звание
            c0 = row.cells[0]
            c0.width = Mm(widths[0])
            apply_cell_valign(c0, fmt)
            p0 = c0.paragraphs[0]
            _setup_par(p0, 0)
            if spec.suppress_hyphens[0]:
                suppress_paragraph_hyphens(p0, True)
            p0.add_run(ent.position_and_degree)

            # Средняя ячейка: линия подписи + подпись, дата
            c1 = row.cells[1]
            c1.width = Mm(widths[1])
            apply_cell_valign(c1, fmt)
            p1 = c1.paragraphs[0]
            _setup_par(p1, 1)
            if spec.suppress_hyphens[1]:
                suppress_paragraph_hyphens(p1, True)
            p1.add_run(defaults.signature_line)
            caption = ent.signature_caption if ent.signature_caption is not None else defaults.executor_signature_caption
            if caption:
                p1_sub = c1.add_paragraph(style=no_indent)
                p1_sub.alignment = cell_aligns[1]
                p1_sub.paragraph_format.line_spacing = line_spacing
                p1_sub.paragraph_format.space_after = space_after
                r_sub = p1_sub.add_run(caption)
                r_sub.font.name = sig_font
                r_sub.font.size = Pt(spec.signature_caption_size_pt)

            # Правая ячейка: И.О. Фамилия + (раздел ...)
            c2 = row.cells[2]
            c2.width = Mm(widths[2])
            apply_cell_valign(c2, fmt)
            p2 = c2.paragraphs[0]
            _setup_par(p2, 2)
            if spec.suppress_hyphens[2]:
                suppress_paragraph_hyphens(p2, True)
            p2.add_run(ent.name)
            if ent.sections_note:
                sec_txt = _wrapped(ent.sections_note.strip(), spec.section_note_template, "text")
                p2_sec = c2.add_paragraph(style=no_indent)
                p2_sec.alignment = cell_aligns[2]
                p2_sec.paragraph_format.line_spacing = line_spacing
                p2_sec.paragraph_format.space_after = space_after
                p2_sec.add_run(sec_txt)


@dataclass(frozen=True)
class NirAbstractData:
    """Данные структурного элемента РЕФЕРАТ (п. 5.3, п. 6.12, Приложение В ГОСТ 7.32-2017).

    ``books``: None — ``cfg.elements.nir.defaults.abstract_books``.
    """

    keywords: Sequence[str]
    paragraphs: Sequence[str]
    pages: int = 0
    books: int | None = None
    figures: int = 0
    tables: int = 0
    sources: int = 0
    appendices: int = 0
    stats_line: str | None = None


def add_nir_abstract(
    doc,
    data: NirAbstractData,
    *,
    heading: str | None = None,
    in_toc: bool = False,
) -> None:
    """Сформировать РЕФЕРАТ строго по п. 5.3 и п. 6.12 ГОСТ 7.32-2017."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.nir.abstract
    defaults = cfg.elements.nir.defaults
    add_heading(doc, heading if heading is not None else spec.heading, level=1, numbered=False, in_toc=in_toc)

    # 1. Сведения об объёме (с абзацного отступа, через запятые)
    if data.stats_line:
        stats = data.stats_line
    else:
        books = data.books if data.books is not None else defaults.abstract_books
        parts = [spec.stats_pages.format(pages=data.pages)]
        if books:
            parts.append(spec.stats_books.format(books=books))
        parts.append(spec.stats_figures.format(figures=data.figures))
        parts.append(spec.stats_tables.format(tables=data.tables))
        parts.append(spec.stats_sources.format(sources=data.sources))
        parts.append(spec.stats_appendices.format(appendices=data.appendices))
        joined = spec.stats_separator.join(parts)
        stats = joined if joined.endswith(spec.stats_end) else f"{joined}{spec.stats_end}"
    add_text(doc, stats, style=spec.stats_style)

    # 2. Ключевые слова (5–15, ПРОПИСНЫМИ, без абзацного отступа, без переносов, БЕЗ точки в конце)
    kw_str = spec.keywords_separator.join(
        k.strip().upper().rstrip(spec.keywords_strip_chars) for k in data.keywords if k.strip()
    )
    add_text(
        doc,
        kw_str,
        style=spec.keywords_style,
        suppress_hyphens=True if spec.keywords_suppress_hyphens else None,
    )

    # 3. Текст реферата (с абзацного отступа, без пустых строк)
    for para in data.paragraphs:
        add_text(doc, para, style=spec.paragraph_style)


def _strip_end_punct(text: str, chars: str) -> str:
    return text.strip().rstrip(chars)


def _entry_line(terms_spec, dash: str, key: str, value: str) -> str:
    return terms_spec.entry_template.format(key=key, dash=dash, value=value)


def add_nir_terms(
    doc,
    items: Sequence[tuple[str, str]],
    *,
    heading: str | None = None,
    intro: str | None = UNSET,  # type: ignore[assignment]
    as_table: bool = False,
    sort_alphabetically: bool = True,
    in_toc: bool = True,
    strip_trailing_punct: bool = True,
) -> None:
    """
    Сформировать структурный элемент ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ по п. 5.5 и п. 6.14 ГОСТ 7.32-2017:
    - столбцом без абзацного отступа, по алфавиту, без знаков препинания в конце строки;
    - либо двухколоночной таблицей (as_table=True).

    Тексты по умолчанию — ``cfg.elements.nir.terms``; ``intro=None`` или ``""`` — без вводной фразы.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.nir.terms
    add_heading(doc, heading if heading is not None else spec.terms_heading, level=1, numbered=False, in_toc=in_toc)
    if intro is UNSET:
        intro = spec.terms_intro
    if intro:
        add_text(doc, intro, style=spec.intro_style)

    rows = list(items)
    if sort_alphabetically:
        rows.sort(key=lambda pair: pair[0].strip().lower())

    chars = spec.strip_chars
    if as_table:
        clean_rows = [
            [_strip_end_punct(term, chars) if strip_trailing_punct else term, _strip_end_punct(defn, chars) if strip_trailing_punct else defn]
            for term, defn in rows
        ]
        w_term = round(cfg.body_width_mm * spec.table_term_fraction, 1)
        w_def = round(cfg.body_width_mm - w_term, 1)
        add_table(doc, [list(spec.table_headers)], clean_rows, [w_term, w_def])
        return

    dash = cfg.dash_char
    for term, defn in rows:
        t_clean = term.strip()
        d_clean = _strip_end_punct(defn, chars) if strip_trailing_punct else defn.strip()
        add_text(doc, _entry_line(spec, dash, t_clean, d_clean), style=spec.entry_style)


def add_nir_abbreviations(
    doc,
    items: Sequence[tuple[str, str]],
    *,
    heading: str | None = None,
    intro: str | None = UNSET,  # type: ignore[assignment]
    sort_alphabetically: bool = True,
    in_toc: bool = True,
    strip_trailing_punct: bool = True,
) -> None:
    """
    Сформировать элемент ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ по п. 5.6 и п. 6.15 ГОСТ 7.32-2017:
    без абзацного отступа, в алфавитном порядке, без знаков препинания в конце строки.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.nir.terms
    add_heading(
        doc, heading if heading is not None else spec.abbreviations_heading, level=1, numbered=False, in_toc=in_toc
    )
    if intro is UNSET:
        intro = spec.abbreviations_intro
    if intro:
        add_text(doc, intro, style=spec.intro_style)

    rows = list(items)
    if sort_alphabetically:
        rows.sort(key=lambda pair: pair[0].strip().lower())

    dash = cfg.dash_char
    for abbr, desc in rows:
        a_clean = abbr.strip()
        d_clean = _strip_end_punct(desc, spec.strip_chars) if strip_trailing_punct else desc.strip()
        add_text(doc, _entry_line(spec, dash, a_clean, d_clean), style=spec.entry_style)


def add_nir_combined_terms_and_abbreviations(
    doc,
    terms: Sequence[tuple[str, str]],
    abbreviations: Sequence[tuple[str, str]],
    *,
    heading: str | None = None,
    intro: str | None = UNSET,  # type: ignore[assignment]
    sort_alphabetically: bool = True,
    in_toc: bool = True,
) -> None:
    """Сформировать объединённый структурный элемент по допуску п. 5.6.2 ГОСТ 7.32-2017."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.nir.terms
    add_heading(doc, heading if heading is not None else spec.combined_heading, level=1, numbered=False, in_toc=in_toc)
    if intro is UNSET:
        intro = spec.combined_intro
    if intro:
        add_text(doc, intro, style=spec.intro_style)

    merged = list(terms) + list(abbreviations)
    if sort_alphabetically:
        merged.sort(key=lambda pair: pair[0].strip().lower())

    dash = cfg.dash_char
    for key, val in merged:
        add_text(doc, _entry_line(spec, dash, key.strip(), _strip_end_punct(val, spec.strip_chars)), style=spec.entry_style)
