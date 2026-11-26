"""Настройка колонтитулов, нумерации страниц и вставки полей Word (PAGE, TOC)."""

from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from ..config import DocConfig
from .styles import resolve_paragraph_style


def add_field(
    paragraph,
    field_text: str,
    *,
    font_name: str,
    font_size_pt: float,
    placeholder: str = "1",
) -> None:
    """Вставить вычисляемое поле Word (PAGE, TOC и др.)."""
    for kind, content in (
        ("begin", None),
        ("instr", f" {field_text} "),
        ("separate", None),
        ("text", placeholder),
        ("end", None),
    ):
        run = paragraph.add_run()
        run.font.name = font_name
        run.font.size = Pt(font_size_pt)
        if kind in {"begin", "separate", "end"}:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), kind)
            run._r.append(fld)
        elif kind == "instr":
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = content
            run._r.append(it)
        elif kind == "text":
            run.text = content


def _clear_header_footer(hf) -> None:
    hf.is_linked_to_previous = False
    for extra in list(hf.paragraphs[1:]):
        extra._element.getparent().remove(extra._element)
    if hf.paragraphs:
        hf.paragraphs[0].text = ""


_ALIGNMENT = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}


def setup_headers_footers(
    doc,
    cfg: DocConfig,
    *,
    all_sections: bool = True,
) -> None:
    """Настроить верхний/нижний колонтитул и нумерацию страниц согласно ``cfg.header_footer``."""
    spec = cfg.header_footer
    number = spec.page_number
    number_style = resolve_paragraph_style(doc, number.style, cfg)

    sec0 = doc.sections[0]
    _clear_header_footer(sec0.first_page_header)
    _clear_header_footer(sec0.first_page_footer)
    _clear_header_footer(sec0.header)
    _clear_header_footer(sec0.footer)

    area = sec0.footer if number.where == "bottom" else sec0.header
    p1 = area.paragraphs[0]
    p1.style = number_style
    p1.text = ""
    if number.align is not None:
        p1.alignment = _ALIGNMENT[number.align]
    add_field(p1, number.field_code, font_name=number.font, font_size_pt=number.size_pt)

    code = spec.doc_code
    if number.where == "top" and code is not None and code.text:
        p2 = area.add_paragraph(style=resolve_paragraph_style(doc, code.style, cfg))
        run = p2.add_run(code.text)
        run.font.name = code.font
        run.font.size = Pt(code.size_pt)

    if all_sections:
        for sec in list(doc.sections)[1:]:
            sec.header.is_linked_to_previous = True
            sec.footer.is_linked_to_previous = True
            sec.first_page_header.is_linked_to_previous = True
            sec.first_page_footer.is_linked_to_previous = True
