"""Вставка иллюстраций, подрисуночных пояснений и подписей по ГОСТ."""

from __future__ import annotations

from pathlib import Path

from docx.shared import Mm

from ._context import unwrap_doc
from ._util import caption_content, format_kwargs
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
    и подрисуночную подпись (стиль Рисунок (подпись)); оформление — ``cfg.elements.figure``.

    Если передан `number`, подпись формируется автоматически по ``figure.caption``
    (по умолчанию `Рисунок {number} {config.dash_char} {caption}`).
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.figure
    p_img = add_text(doc, "", style=spec.image_style)
    run = p_img.add_run()
    if width_mm is not None:
        run.add_picture(str(img_path), width=Mm(width_mm))
    else:
        run.add_picture(str(img_path))

    # Порядок блоков под рисунком задаёт spec.order (по умолчанию: легенда, примечание, подпись)
    p_cap = None
    for part in spec.order:
        if part == "legend":
            if legend_runs:
                add_text(doc, legend_runs, style=spec.legend_style, **format_kwargs(spec.legend_format))
        elif part == "note":
            if note_text:
                add_note(doc, note_text)
        elif part == "caption":
            if number is not None and isinstance(caption, str):
                final_caption: TextContent = caption_content(
                    spec.caption, dash=cfg.dash_char, num=number, title=caption, title_if_empty=True
                )
            else:
                final_caption = caption
            p_cap = add_text(doc, final_caption, style=spec.caption.style)
    return p_img, p_cap
