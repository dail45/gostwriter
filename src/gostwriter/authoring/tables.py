"""Конструктор таблиц по ГОСТ с поддержкой разрыва на страницы, объединённых шапок и примечаний."""

from __future__ import annotations

from typing import Sequence

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from ..enums import CharacterStyle, ParagraphStyle
from ..setup.styles import resolve_paragraph_style
from ..setup.xml_utils import set_cell_borders, set_table_borders, set_table_cell_margins
from ._context import unwrap_doc
from .text import Span, add_rich_runs, add_text


def _format_cell_para(cell, segments, style_name: ParagraphStyle, align: WD_ALIGN_PARAGRAPH | None = None):
    raw_doc = cell._tc.getroottree()  # noqa: F841 - document accessible via p.part.document
    for extra_p in list(cell.paragraphs[1:]):
        extra_p._element.getparent().remove(extra_p._element)
    p = cell.paragraphs[0]
    p.style = resolve_paragraph_style(p.part.document, style_name)
    p.text = ""
    if segments:
        add_rich_runs(p, segments)
    if align is not None:
        p.alignment = align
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
    col_aligns: Sequence[WD_ALIGN_PARAGRAPH] | None = None,
    no_bottom_border: bool = False,
    no_inner_h: bool = False,
    double_split_after_col: int | None = None,
    footer_notes: Sequence | None = None,
    header_rows_count: int = 1,
    add_trailing_spacer: bool = True,
):
    """
    Создать таблицу по правилам ГОСТ (центрированную, с фиксированной шириной граф,
    автоповтором шапки на новой странице и настраиваемым форматом подписи/продолжения).
    """
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    dash = cfg.dash_char
    total_w_mm = sum(col_widths_mm)
    edge_indent_cm = (
        max(0.0, (cfg.body_width_mm - total_w_mm) / 20.0)
        if cfg.table_caption_align_to_table
        else 0.0
    )

    if caption_num:
        lbl = (
            Span("Таблица", style=CharacterStyle.LETTER_SPACED)
            if cfg.label_letter_spacing
            else "Таблица"
        )
        segs = (
            [lbl, f" {caption_num} {dash} {caption_title}"]
            if caption_title
            else [lbl, f" {caption_num}"]
        )
        add_text(
            doc,
            segs,
            style=ParagraphStyle.TABLE_CAPTION,
            space_after_pt=2 if unit_right else 6,
            left_indent_cm=edge_indent_cm if edge_indent_cm > 0 else None,
            keep_with_next=True,
        )
    elif continuation_label:
        add_text(
            doc,
            [Span(continuation_label, italic=cfg.table_continuation_italic)],
            style=ParagraphStyle.TABLE_CAPTION,
            space_before_pt=6,
            space_after_pt=2 if unit_right else 6,
            left_indent_cm=edge_indent_cm if edge_indent_cm > 0 else None,
            keep_with_next=True,
        )

    if unit_right:
        add_text(
            doc,
            unit_right,
            style=ParagraphStyle.TABLE_CAPTION,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
            space_before_pt=0,
            space_after_pt=4,
            right_indent_cm=edge_indent_cm if edge_indent_cm > 0 else None,
            keep_with_next=True,
        )

    ncols = len(col_widths_mm)
    total_rows = len(headers) + len(rows) + (1 if footer_notes else 0)
    tbl = raw_doc.add_table(rows=total_rows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tblPr = tbl._tbl.tblPr
    tl = tblPr.find(qn("w:tblLayout"))
    if tl is None:
        tl = OxmlElement("w:tblLayout")
        tblPr.append(tl)
    tl.set(qn("w:type"), "fixed")

    inside_h_spec = ("nil", 0, "auto") if no_inner_h else ("single", 4, "000000")
    bottom_spec = ("nil", 0, "auto") if no_bottom_border else ("single", 4, "000000")
    set_table_borders(tbl, insideH=inside_h_spec, bottom=bottom_spec)
    set_table_cell_margins(tbl, top=45, bottom=45, left=90, right=90)

    widths_emu = [Mm(w) for w in col_widths_mm]
    for ci, w_mm in enumerate(col_widths_mm):
        tbl.columns[ci].width = Mm(w_mm)

    # Шапка таблицы
    for ri, hrow in enumerate(headers):
        tr = tbl.rows[ri]
        trPr = tr._tr.get_or_add_trPr()
        if ri < max(header_rows_count, len(headers)):
            trPr.append(OxmlElement("w:tblHeader"))
        trPr.append(OxmlElement("w:cantSplit"))
        for ci, val in enumerate(hrow):
            cell = tr.cells[ci]
            cell.width = widths_emu[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _format_cell_para(cell, val, style_name=ParagraphStyle.TABLE_HEADER)

    if header_merges:
        for (r1, c1, r2, c2) in header_merges:
            c_tl = tbl.cell(r1, c1)
            c_br = tbl.cell(r2, c2)
            c_tl.merge(c_br)
            _format_cell_para(c_tl, headers[r1][c1], style_name=ParagraphStyle.TABLE_HEADER)
            c_tl.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    if no_inner_h and headers:
        for cell in tbl.rows[len(headers) - 1].cells:
            set_cell_borders(cell, bottom=("single", 4, "000000"))

    # Строки данных
    data_start = len(headers)
    for di, drow in enumerate(rows):
        ri = data_start + di
        tr = tbl.rows[ri]
        trPr = tr._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        for ci, val in enumerate(drow):
            cell = tr.cells[ci]
            cell.width = widths_emu[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            al = col_aligns[ci] if col_aligns and ci < len(col_aligns) else WD_ALIGN_PARAGRAPH.LEFT
            _format_cell_para(cell, val, style_name=ParagraphStyle.TABLE_BODY, align=al)

    if double_split_after_col is not None:
        for ri in range(len(headers) + len(rows)):
            set_cell_borders(tbl.cell(ri, double_split_after_col), right=("double", 4, "000000"))

    # Примечания внизу таблицы (над нижней рамкой, отделены сплошной линией)
    if footer_notes:
        fri = len(headers) + len(rows)
        tr = tbl.rows[fri]
        trPr = tr._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        c_first = tr.cells[0]
        c_last = tr.cells[ncols - 1]
        c_first.merge(c_last)
        for extra_p in list(c_first.paragraphs[1:]):
            extra_p._element.getparent().remove(extra_p._element)
        set_cell_borders(c_first, top=("single", 4, "000000"))
        tbl_body_style = resolve_paragraph_style(raw_doc, ParagraphStyle.TABLE_BODY)
        p0 = c_first.paragraphs[0]
        p0.style = tbl_body_style
        p0.text = ""
        for ni, note_line in enumerate(footer_notes):
            p_cur = p0 if ni == 0 else c_first.add_paragraph(style=tbl_body_style)
            add_rich_runs(p_cur, note_line)

    if no_bottom_border and not footer_notes:
        last_ri = len(headers) + len(rows) - 1
        for ci in range(ncols):
            set_cell_borders(tbl.cell(last_ri, ci), bottom=("nil", 0, "auto"))

    if add_trailing_spacer:
        add_text(doc, "", style=ParagraphStyle.NO_INDENT, space_before_pt=0, space_after_pt=6)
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
    header_rows_count=1,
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
