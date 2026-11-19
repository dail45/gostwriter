"""Высокоуровневый API вставки текста, форматированных фрагментов (Span) и заголовков."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Sequence

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from ..enums import BuiltinParagraphStyle, CharacterStyle, ParagraphStyle
from ..setup.styles import resolve_character_style, resolve_paragraph_style
from ..setup.xml_utils import clear_numpr, set_numpr, suppress_paragraph_hyphens
from ._context import unwrap_doc


@dataclass(frozen=True)
class Span:
    """Типизированный фрагмент текста внутри абзаца (замена сырого кортежа)."""

    text: str
    style: CharacterStyle | str | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    font_name: str | None = None
    size_pt: float | None = None
    sup: bool = False
    sub: bool = False
    spaced_twips: int | None = None
    all_caps: bool | None = None


TextSegment = str | Span | tuple[str, dict[str, Any]]
TextContent = str | Sequence[TextSegment]


def _apply_run_opts(r, doc, opts: dict[str, Any]) -> None:
    if opts.get("style"):
        r.style = resolve_character_style(doc, opts["style"])
    if opts.get("bold") is not None:
        r.bold = opts["bold"]
    if opts.get("italic") is not None:
        r.italic = opts["italic"]
    if opts.get("underline") is not None:
        r.underline = opts["underline"]
    if opts.get("size_pt") is not None:
        r.font.size = Pt(opts["size_pt"])
    if opts.get("font_name"):
        r.font.name = opts["font_name"]
    if opts.get("sup"):
        r.font.superscript = True
    if opts.get("sub"):
        r.font.subscript = True
    if opts.get("spaced") is not None:
        rPr = r._r.get_or_add_rPr()
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(opts["spaced"]))
        rPr.append(sp)
    if opts.get("caps") is not None:
        r.font.all_caps = opts["caps"]


def add_rich_runs(paragraph, content: TextContent) -> None:
    """Добавить в существующий абзац простой текст или последовательность Span / (text, opts)."""
    if isinstance(content, str):
        paragraph.add_run(content)
        return
    if isinstance(content, Span):
        content = [content]

    doc = paragraph.part.document
    for seg in content:
        if isinstance(seg, str):
            paragraph.add_run(seg)
            continue
        if isinstance(seg, Span):
            r = paragraph.add_run(seg.text)
            _apply_run_opts(
                r,
                doc,
                {
                    "style": seg.style,
                    "bold": seg.bold,
                    "italic": seg.italic,
                    "underline": seg.underline,
                    "font_name": seg.font_name,
                    "size_pt": seg.size_pt,
                    "sup": seg.sup,
                    "sub": seg.sub,
                    "spaced": seg.spaced_twips,
                    "caps": seg.all_caps,
                },
            )
            continue
        txt, opts = seg
        r = paragraph.add_run(txt)
        _apply_run_opts(r, doc, opts)


def add_text(
    doc,
    content: TextContent = "",
    style: ParagraphStyle | BuiltinParagraphStyle | str = ParagraphStyle.NORMAL,
    *,
    align: WD_ALIGN_PARAGRAPH | None = None,
    space_before_pt: float | None = None,
    space_after_pt: float | None = None,
    first_line_cm: float | None = None,
    left_indent_cm: float | None = None,
    right_indent_cm: float | None = None,
    line_spacing: float | None = None,
    keep_with_next: bool | None = None,
    suppress_hyphens: bool | None = None,
    num_id: int | None = None,
    ilvl: int = 0,
):
    """Вставить абзац текста с заданным стилем из Enum ParagraphStyle и опциональными переопределениями."""
    raw_doc, _cfg, _nh, _fn = unwrap_doc(doc)
    resolved_style = resolve_paragraph_style(raw_doc, style)
    p = raw_doc.add_paragraph(style=resolved_style)

    if content:
        add_rich_runs(p, content)

    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    if space_before_pt is not None:
        pf.space_before = Pt(space_before_pt)
    if space_after_pt is not None:
        pf.space_after = Pt(space_after_pt)
    if first_line_cm is not None:
        pf.first_line_indent = Cm(first_line_cm)
    if left_indent_cm is not None:
        pf.left_indent = Cm(left_indent_cm)
    if right_indent_cm is not None:
        pf.right_indent = Cm(right_indent_cm)
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if keep_with_next is not None:
        pf.keep_with_next = keep_with_next
    if suppress_hyphens is not None:
        suppress_paragraph_hyphens(p, suppress=suppress_hyphens)
    if num_id is not None:
        if num_id == 0:
            # Явный 0 в OOXML отключает наследование numPr из pStyle
            set_numpr(p._p.get_or_add_pPr(), 0, ilvl)
        else:
            set_numpr(p._p.get_or_add_pPr(), num_id, ilvl)
    return p


def add_heading(
    doc,
    title: str,
    level: int = 1,
    *,
    numbered: bool = True,
    in_toc: bool = True,
):
    """Вставить заголовок раздела, подраздела, пункта, подпункта или структурного элемента."""
    if not numbered:
        style = ParagraphStyle.HEADING_UNNUMBERED if in_toc else ParagraphStyle.HEADING_NO_TOC
        return add_text(doc, title, style=style)

    if not 1 <= level <= 9:
        raise ValueError(f"Уровень заголовка должен быть от 1 до 9, получено: {level}")

    heading_styles = (
        ParagraphStyle.HEADING_1,
        ParagraphStyle.HEADING_2,
        ParagraphStyle.HEADING_3,
        ParagraphStyle.HEADING_4,
        ParagraphStyle.HEADING_5,
        ParagraphStyle.HEADING_6,
        ParagraphStyle.HEADING_7,
        ParagraphStyle.HEADING_8,
        ParagraphStyle.HEADING_9,
    )
    return add_text(doc, title, style=heading_styles[level - 1])


def add_point(doc, content: TextContent):
    """Вставить нумерованный пункт без заголовка (стиль ParagraphStyle.POINT)."""
    return add_text(doc, content, style=ParagraphStyle.POINT)
