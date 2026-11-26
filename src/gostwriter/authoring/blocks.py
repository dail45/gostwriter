"""Блочные элементы ГОСТ-документа: оглавление, примечания, примеры, код, приложения, выноски."""

from __future__ import annotations

from typing import Callable, Sequence

from docx.shared import Mm, Pt

from ..enums import AppendixStatus
from ..setup.headers_footers import add_field
from ..setup.styles import resolve_paragraph_style
from ._context import unwrap_doc
from ._util import UNSET, add_spacer, apply_run_props, apply_table_format, format_kwargs
from .text import Span, TextContent, add_rich_runs, add_text


def _is_single_rich_content(content: object) -> bool:
    if isinstance(content, (str, Span)):
        return True
    if isinstance(content, Sequence) and len(content) > 0:
        return isinstance(content[0], (tuple, Span))
    return False


def add_toc(
    doc,
    levels: str | None = None,
    *,
    heading: str | None = UNSET,  # type: ignore[assignment]
    placeholder: str | None = None,
):
    """Вставить оглавление (заголовок вне оглавления + автообновляемое поле Word TOC).

    Умолчания берутся из ``cfg.elements.toc``: ``levels=None`` — ``toc.levels``, ``placeholder=None`` —
    ``toc.placeholder``, ``heading`` не передан — ``toc.heading``; ``heading=None`` или ``""`` — без заголовка.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.toc
    if heading is UNSET:
        heading = spec.heading
    if levels is None:
        levels = spec.levels
    if placeholder is None:
        placeholder = spec.placeholder
    if heading:
        add_text(doc, heading, style=spec.heading_style)
    p = add_text(doc, "", style=spec.paragraph_style)
    add_field(
        p,
        spec.field_template.format(levels=levels),
        font_name=spec.font,
        font_size_pt=spec.size_pt,
        placeholder=placeholder,
    )
    return p


def _labeled_content(spec, content, *, dash: str, merge_label: bool) -> list:
    """Сегменты «Метка — содержимое»: метка (со стилем разрядки или простой строкой) + ``single_after_label``."""
    after = spec.single_after_label.format(dash=dash)
    if spec.label_char_style is not None:
        segs: list = [Span(spec.label_single, style=spec.label_char_style), after]
    elif merge_label:
        segs = [f"{spec.label_single}{after}"]
    else:
        segs = [spec.label_single, after]
    if isinstance(content, (str, Span)):
        segs.append(content)
    else:
        segs.extend(content)
    return segs


def _label_plural(spec):
    if spec.label_char_style is not None:
        return Span(spec.label_plural, style=spec.label_char_style)
    return spec.label_plural


def _add_labeled_block(doc, spec, content, *, dash: str, merge_label: bool):
    """Общая сборка «Примечание/Пример»: одиночный вариант или заголовок + пронумерованные пункты."""
    if _is_single_rich_content(content):
        return add_text(doc, _labeled_content(spec, content, dash=dash, merge_label=merge_label), style=spec.style)

    items = list(content)
    add_text(doc, [_label_plural(spec)], style=spec.style, **format_kwargs(spec.title_format))
    result = []
    for idx, item in enumerate(items, start=1):
        segs = [spec.item_template.format(idx=idx)]
        if isinstance(item, (str, Span)):
            segs.append(item)
        else:
            segs.extend(item)
        is_last = idx == len(items)
        p = add_text(
            doc,
            segs,
            style=spec.style,
            **format_kwargs(
                spec.item_format,
                space_after_pt=spec.last_item_space_after_pt if is_last else spec.item_format.space_after_pt,
            ),
        )
        result.append(p)
    return result


def add_note(doc, content: TextContent | Sequence[TextContent]):
    """Вставить одиночное или множественное Примечание согласно ``cfg.elements.note``."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    return _add_labeled_block(doc, cfg.elements.note, content, dash=cfg.dash_char, merge_label=False)


def add_example(doc, content: TextContent | Sequence[TextContent]):
    """Вставить одиночный или множественный Пример согласно ``cfg.elements.example``."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    return _add_labeled_block(doc, cfg.elements.example, content, dash=cfg.dash_char, merge_label=True)


def add_code_block(doc, lines: Sequence[str], caption: str | None = None):
    """Вставить блок листинга программного кода стилем ``cfg.elements.code.style``."""
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.code
    lines_list = list(lines)
    if caption:
        add_text(doc, caption, style=spec.caption_style, **format_kwargs(spec.caption_format))
    created = []
    for i, line in enumerate(lines_list):
        p = add_text(
            doc,
            line if line else spec.empty_line_text,
            style=spec.style,
            keep_with_next=(i < len(lines_list) - 1) if spec.keep_lines_together else None,
        )
        created.append(p)
    add_spacer(doc, spec.trailing_spacer)
    return created


def add_appendix_heading(doc, code: str, status: AppendixStatus | str, title: str):
    """
    Вставить заголовок приложения единым абзацем (outlineLvl=0) с мягкими переносами,
    чтобы автооглавление Word выводило приложение одной строкой. Оформление — ``cfg.elements.appendix``.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.appendix
    status_str = status.value if isinstance(status, AppendixStatus) else str(status)

    p = add_text(doc, "", style=spec.style)

    r1 = p.add_run(spec.code_template.format(label=spec.label, code=code))
    apply_run_props(r1, spec.label_run)
    r1.add_break()

    r2 = p.add_run(spec.status_template.format(status=status_str))
    apply_run_props(r2, spec.status_run)
    r2.add_break()

    title_str = title.upper() if spec.title_upper else title
    r3 = p.add_run(title_str)
    apply_run_props(r3, spec.title_run)
    return p


def add_callout_box(
    doc,
    title: str,
    builder_fn: Callable[[object, object], None],
    *,
    width_mm: float | None = None,
):
    """Визуально обособленная рамка (по умолчанию во всю ширину полосы набора), оформление — ``cfg.elements.callout``."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.callout
    fmt = cfg.styles.table[spec.format]
    box_w = width_mm if width_mm is not None else cfg.body_width_mm

    tbl = raw_doc.add_table(rows=1, cols=1)
    apply_table_format(tbl, fmt)
    tbl.columns[0].width = Mm(box_w)
    cell = tbl.cell(0, 0)
    cell.width = Mm(box_w)
    p0 = cell.paragraphs[0]
    p0.style = resolve_paragraph_style(raw_doc, spec.title_style, cfg)
    p0.text = ""
    run = spec.title_run
    add_rich_runs(
        p0,
        [Span(title, bold=run.bold, italic=run.italic, underline=run.underline, size_pt=run.size_pt, font_name=run.font)],
    )
    p0.paragraph_format.space_after = Pt(spec.title_space_after_pt)
    p0.paragraph_format.keep_with_next = spec.title_keep_with_next
    builder_fn(cell, raw_doc)
    add_spacer(doc, spec.trailing_spacer)
    return tbl
