"""Конструктор таблиц по ГОСТ с поддержкой разрыва на страницы, объединённых шапок и примечаний."""

from __future__ import annotations

from typing import Sequence

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Mm

from ..setup.styles import resolve_paragraph_style
from ..setup.xml_utils import set_cell_borders
from ._context import unwrap_doc
from ._util import (
    add_spacer,
    apply_cell_valign,
    apply_table_format,
    border_tuple,
    caption_content,
    format_kwargs,
    to_wd_align,
)
from .text import Span, add_rich_runs, add_text


def _format_cell_para(cell, segments, style_name, align: WD_ALIGN_PARAGRAPH | str | None = None, cfg=None):
    for extra_p in list(cell.paragraphs[1:]):
        extra_p._element.getparent().remove(extra_p._element)
    p = cell.paragraphs[0]
    p.style = resolve_paragraph_style(p.part.document, style_name, cfg)
    p.text = ""
    if segments:
        add_rich_runs(p, segments)
    if align is not None:
        p.alignment = to_wd_align(align)
    return p


def add_table(
    doc,
    headers: Sequence[Sequence],
    rows: Sequence[Sequence],
    col_widths_mm: Sequence[float],
    *,
    caption_num: str | None = None,
    caption_title: str | None = None,
    continuation_label: str | None = None,
    unit_right: str | None = None,
    header_merges: Sequence[tuple[int, int, int, int]] | None = None,
    col_aligns: Sequence[WD_ALIGN_PARAGRAPH | str] | None = None,
    no_bottom_border: bool = False,
    no_inner_h: bool = False,
    double_split_after_col: int | None = None,
    footer_notes: Sequence | None = None,
    header_rows_count: int | None = None,
    add_trailing_spacer: bool = True,
):
    """
    Создать таблицу по правилам ГОСТ (центрированную, с фиксированной шириной граф,
    автоповтором шапки на новой странице и настраиваемым форматом подписи/продолжения).
    Оформление — ``cfg.elements.table`` и формат ``cfg.styles.table[spec.format]``.

    ``header_rows_count``: ``None`` (по умолчанию) — повторяются все строки шапки; целое ``N`` — флаг повтора
    (``w:tblHeader``) получают только первые ``N`` строк шапки. Действует, если у формата включён ``repeat_header``.
    """
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.table
    fmt = cfg.styles.table[spec.format]
    dash = cfg.dash_char
    total_w_mm = sum(col_widths_mm)
    edge_indent_cm = (
        max(0.0, (cfg.body_width_mm - total_w_mm) / 20.0)
        if spec.caption_align_to_table
        else 0.0
    )
    space_after_cap = spec.caption_space_after_with_unit_pt if unit_right else spec.caption_space_after_pt

    if caption_num:
        segs = caption_content(spec.caption, dash=dash, num=caption_num, title=caption_title, split_label=True)
        add_text(
            doc,
            segs,
            style=spec.caption.style,
            space_after_pt=space_after_cap,
            left_indent_cm=edge_indent_cm if edge_indent_cm > 0 else None,
            keep_with_next=spec.caption_keep_with_next,
        )
    elif continuation_label:
        add_text(
            doc,
            [Span(continuation_label, italic=spec.continuation_italic)],
            style=spec.caption.style,
            space_before_pt=spec.continuation_space_before_pt,
            space_after_pt=space_after_cap,
            left_indent_cm=edge_indent_cm if edge_indent_cm > 0 else None,
            keep_with_next=spec.caption_keep_with_next,
        )

    if unit_right:
        add_text(
            doc,
            unit_right,
            style=spec.unit_style,
            **format_kwargs(
                spec.unit_format,
                right_indent_cm=edge_indent_cm if edge_indent_cm > 0 else None,
            ),
        )

    ncols = len(col_widths_mm)
    total_rows = len(headers) + len(rows) + (1 if footer_notes else 0)
    tbl = raw_doc.add_table(rows=total_rows, cols=ncols)
    apply_table_format(
        tbl,
        fmt,
        inside_h=spec.nil_border if no_inner_h else None,
        bottom=spec.nil_border if no_bottom_border else None,
    )

    widths_emu = [Mm(w) for w in col_widths_mm]
    for ci, w_mm in enumerate(col_widths_mm):
        tbl.columns[ci].width = Mm(w_mm)

    # Шапка таблицы
    for ri, hrow in enumerate(headers):
        tr = tbl.rows[ri]
        trPr = tr._tr.get_or_add_trPr()
        if fmt.repeat_header and (header_rows_count is None or ri < header_rows_count):
            trPr.append(OxmlElement("w:tblHeader"))
        if fmt.cant_split_rows:
            trPr.append(OxmlElement("w:cantSplit"))
        for ci, val in enumerate(hrow):
            cell = tr.cells[ci]
            cell.width = widths_emu[ci]
            apply_cell_valign(cell, fmt)
            _format_cell_para(cell, val, spec.header_style, cfg=cfg)

    if header_merges:
        for (r1, c1, r2, c2) in header_merges:
            c_tl = tbl.cell(r1, c1)
            c_br = tbl.cell(r2, c2)
            c_tl.merge(c_br)
            _format_cell_para(c_tl, headers[r1][c1], spec.header_style, cfg=cfg)
            apply_cell_valign(c_tl, fmt)

    if no_inner_h and headers:
        for cell in tbl.rows[len(headers) - 1].cells:
            set_cell_borders(cell, bottom=border_tuple(spec.header_separator_border))

    # Строки данных
    data_start = len(headers)
    for di, drow in enumerate(rows):
        ri = data_start + di
        tr = tbl.rows[ri]
        trPr = tr._tr.get_or_add_trPr()
        if fmt.cant_split_rows:
            trPr.append(OxmlElement("w:cantSplit"))
        for ci, val in enumerate(drow):
            cell = tr.cells[ci]
            cell.width = widths_emu[ci]
            apply_cell_valign(cell, fmt)
            al = col_aligns[ci] if col_aligns and ci < len(col_aligns) else spec.default_col_align
            _format_cell_para(cell, val, spec.body_style, align=al, cfg=cfg)

    if double_split_after_col is not None:
        for ri in range(len(headers) + len(rows)):
            set_cell_borders(tbl.cell(ri, double_split_after_col), right=border_tuple(spec.double_split_line))

    # Примечания внизу таблицы (над нижней рамкой, отделены сплошной линией)
    if footer_notes:
        fri = len(headers) + len(rows)
        tr = tbl.rows[fri]
        trPr = tr._tr.get_or_add_trPr()
        if fmt.cant_split_rows:
            trPr.append(OxmlElement("w:cantSplit"))
        c_first = tr.cells[0]
        c_last = tr.cells[ncols - 1]
        c_first.merge(c_last)
        for extra_p in list(c_first.paragraphs[1:]):
            extra_p._element.getparent().remove(extra_p._element)
        set_cell_borders(c_first, top=border_tuple(spec.footer_notes_border))
        notes_style = resolve_paragraph_style(raw_doc, spec.footer_notes_style, cfg)
        p0 = c_first.paragraphs[0]
        p0.style = notes_style
        p0.text = ""
        for ni, note_line in enumerate(footer_notes):
            p_cur = p0 if ni == 0 else c_first.add_paragraph(style=notes_style)
            add_rich_runs(p_cur, note_line)

    if no_bottom_border and not footer_notes:
        last_ri = len(headers) + len(rows) - 1
        for ci in range(ncols):
            set_cell_borders(tbl.cell(last_ri, ci), bottom=border_tuple(spec.nil_border))

    if add_trailing_spacer:
        add_spacer(doc, spec.trailing_spacer)
    return tbl


def add_gost_table(
    doc,
    headers,
    rows,
    col_widths_mm,
    caption_num=None,
    caption_title=None,
    continuation_label=None,
    unit_right=None,
    header_merges=None,
    col_aligns=None,
    no_bottom_border=False,
    no_inner_h=False,
    double_split_after_col=None,
    footer_notes=None,
    header_rows_count=None,
    add_trailing_spacer=True,
):
    """Алиас обратной совместимости для add_table() с позиционными/именованными аргументами."""
    return add_table(
        doc,
        headers,
        rows,
        col_widths_mm,
        caption_num=caption_num,
        caption_title=caption_title,
        continuation_label=continuation_label,
        unit_right=unit_right,
        header_merges=header_merges,
        col_aligns=col_aligns,
        no_bottom_border=no_bottom_border,
        no_inner_h=no_inner_h,
        double_split_after_col=double_split_after_col,
        footer_notes=footer_notes,
        header_rows_count=header_rows_count,
        add_trailing_spacer=add_trailing_spacer,
    )
