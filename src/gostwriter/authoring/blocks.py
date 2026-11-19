"""Блочные элементы ГОСТ-документа: оглавление, примечания, примеры, код, приложения, выноски."""

from __future__ import annotations

from typing import Callable, Sequence

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Mm, Pt

from ..enums import AppendixStatus, CharacterStyle, ParagraphStyle
from ..setup.headers_footers import add_field
from ..setup.styles import resolve_paragraph_style
from ..setup.xml_utils import set_table_borders, set_table_cell_margins
from ._context import unwrap_doc
from .text import Span, TextContent, add_heading, add_rich_runs, add_text


def _is_single_rich_content(content: object) -> bool:
    if isinstance(content, (str, Span)):
        return True
    if isinstance(content, Sequence) and len(content) > 0:
        return isinstance(content[0], (tuple, Span))
    return False


def add_toc(
    doc,
    levels: str = "1-4",
    *,
    heading: str | None = "СОДЕРЖАНИЕ",
    placeholder: str = "Для обновления оглавления нажмите F9 в Microsoft Word",
):
    """Вставить оглавление (заголовок вне оглавления + автообновляемое поле Word TOC)."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    if heading:
        add_heading(doc, heading, level=1, numbered=False, in_toc=False)
    p = add_text(doc, "", style=ParagraphStyle.NO_INDENT)
    add_field(
        p,
        f'TOC \\o "{levels}" \\h \\z \\u',
        font_name=cfg.font_body,
        font_size_pt=cfg.size_body_pt,
        placeholder=placeholder,
    )
    return p


def add_note(doc, content: TextContent | Sequence[TextContent]):
    """Вставить одиночное или множественное Примечание согласно StyleConfig."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    dash = cfg.dash_char

    if _is_single_rich_content(content):
        label = (
            Span("Примечание", style=CharacterStyle.LETTER_SPACED)
            if cfg.label_letter_spacing
            else "Примечание"
        )
        segs: list = [label, f" {dash} "]
        if isinstance(content, (str, Span)):
            segs.append(content)
        else:
            segs.extend(content)
        return add_text(doc, segs, style=ParagraphStyle.NOTE)

    items = list(content)
    title_seg = (
        Span("Примечания", style=CharacterStyle.LETTER_SPACED)
        if cfg.label_letter_spacing
        else "Примечания"
    )
    add_text(doc, [title_seg], style=ParagraphStyle.NOTE, space_after_pt=0, keep_with_next=True)
    result = []
    for idx, item in enumerate(items, start=1):
        segs = [f"{idx} "]
        if isinstance(item, (str, Span)):
            segs.append(item)
        else:
            segs.extend(item)
        p = add_text(
            doc,
            segs,
            style=ParagraphStyle.NOTE,
            space_before_pt=0,
            space_after_pt=0 if idx < len(items) else 6,
        )
        result.append(p)
    return result


def add_example(doc, content: TextContent | Sequence[TextContent]):
    """Вставить одиночный или множественный Пример согласно StyleConfig."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    dash = cfg.dash_char

    if _is_single_rich_content(content):
        segs: list = [f"Пример {dash} "]
        if isinstance(content, (str, Span)):
            segs.append(content)
        else:
            segs.extend(content)
        return add_text(doc, segs, style=ParagraphStyle.EXAMPLE)

    items = list(content)
    add_text(doc, "Примеры", style=ParagraphStyle.EXAMPLE, space_after_pt=0, keep_with_next=True)
    result = []
    for idx, item in enumerate(items, start=1):
        segs = [f"{idx} "]
        if isinstance(item, (str, Span)):
            segs.append(item)
        else:
            segs.extend(item)
        p = add_text(
            doc,
            segs,
            style=ParagraphStyle.EXAMPLE,
            space_before_pt=0,
            space_after_pt=3 if idx == len(items) else 0,
        )
        result.append(p)
    return result


def add_code_block(doc, lines: Sequence[str], caption: str | None = None):
    """Вставить блок листинга программного кода стилем ParagraphStyle.CODE_BLOCK."""
    lines_list = list(lines)
    if caption:
        add_text(
            doc,
            caption,
            style=ParagraphStyle.NORMAL,
            space_before_pt=6,
            space_after_pt=4,
            first_line_cm=0.0,
            keep_with_next=True,
        )
    created = []
    for i, line in enumerate(lines_list):
        p = add_text(
            doc,
            line if line else " ",
            style=ParagraphStyle.CODE_BLOCK,
            keep_with_next=(i < len(lines_list) - 1),
        )
        created.append(p)
    add_text(doc, "", style=ParagraphStyle.NO_INDENT, space_before_pt=0, space_after_pt=6)
    return created


def add_appendix_heading(doc, code: str, status: AppendixStatus | str, title: str):
    """
    Вставить заголовок приложения единым абзацем (outlineLvl=0) с мягкими переносами,
    чтобы автооглавление Word выводило приложение одной строкой.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    status_str = status.value if isinstance(status, AppendixStatus) else str(status)

    p = add_text(doc, "", style=ParagraphStyle.APPENDIX)

    r1 = p.add_run(f"ПРИЛОЖЕНИЕ {code}")
    r1.bold = True
    r1.font.all_caps = True
    r1.add_break()

    r2 = p.add_run(f"({status_str})")
    if cfg.appendix_title_all_caps:
        # В ВКР статус набирается курсивом
        r2.bold = False
        r2.italic = True
    else:
        # В ГОСТ 7.32-2017 (Приложения А-Е) статус набирается прямым полужирным
        r2.bold = True
        r2.italic = False
    r2.font.all_caps = False
    r2.add_break()

    title_str = title.upper() if cfg.appendix_title_all_caps else title
    r3 = p.add_run(title_str)
    r3.bold = True
    r3.font.all_caps = cfg.appendix_title_all_caps
    return p


def add_callout_box(
    doc,
    title: str,
    builder_fn: Callable[[object, object], None],
    *,
    width_mm: float | None = None,
):
    """Визуально обособленная рамка (по умолчанию во всю ширину полосы набора из StyleConfig)."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    box_w = width_mm if width_mm is not None else cfg.body_width_mm

    tbl = raw_doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Mm(box_w)
    set_table_borders(
        tbl,
        top=("single", 6, "555555"),
        bottom=("single", 6, "555555"),
        left=("single", 6, "555555"),
        right=("single", 6, "555555"),
        insideH=("nil", 0, "auto"),
        insideV=("nil", 0, "auto"),
    )
    set_table_cell_margins(tbl, top=100, bottom=100, left=140, right=140)
    cell = tbl.cell(0, 0)
    cell.width = Mm(box_w)
    p0 = cell.paragraphs[0]
    p0.style = resolve_paragraph_style(raw_doc, ParagraphStyle.NO_INDENT)
    p0.text = ""
    add_rich_runs(p0, [Span(title, bold=True, italic=True, size_pt=12)])
    p0.paragraph_format.space_after = Pt(6)
    p0.paragraph_format.keep_with_next = True
    builder_fn(cell, raw_doc)
    add_text(doc, "", style=ParagraphStyle.NO_INDENT, space_before_pt=0, space_after_pt=6)
    return tbl
