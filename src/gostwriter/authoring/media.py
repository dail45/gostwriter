"""Вставка иллюстраций, подрисуночных пояснений и подписей по ГОСТ."""

from __future__ import annotations

from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm

from ..enums import ParagraphStyle
from ._context import unwrap_doc
from .blocks import add_note
from .text import TextContent, add_text


def add_figure(
    doc,
    img_path: str | Path,
    caption: TextContent,
    *,
    number: str | None = None,
    width_mm: float | None = None,
    legend_runs: TextContent | None = None,
    note_text: TextContent | None = None,
):
    """
    Вставить центрированную иллюстрацию (стиль Рисунок), опциональную легенду/примечание
    и подрисуночную подпись (стиль Рисунок (подпись)).

    Если передан `number`, подпись формируется автоматически как
    `Рисунок {number} {config.dash_char} {caption}`.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    p_img = add_text(doc, "", style=ParagraphStyle.FIGURE)
    run = p_img.add_run()
    if width_mm is not None:
        run.add_picture(str(img_path), width=Mm(width_mm))
    else:
        run.add_picture(str(img_path))

    if legend_runs:
        add_text(
            doc,
            legend_runs,
            style=ParagraphStyle.NO_INDENT,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before_pt=0,
            space_after_pt=4,
            line_spacing=1.0,
            keep_with_next=True,
        )

    if note_text:
        add_note(doc, note_text)

    if number is not None and isinstance(caption, str):
        final_caption: TextContent = f"Рисунок {number} {cfg.dash_char} {caption}"
    else:
        final_caption = caption

    p_cap = add_text(doc, final_caption, style=ParagraphStyle.FIGURE_CAPTION)
    return p_img, p_cap
