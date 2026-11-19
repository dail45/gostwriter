"""Настройка колонтитулов, нумерации страниц и вставки полей Word (PAGE, TOC)."""

from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from ..config import StyleConfig
from ..enums import PageNumberPosition, ParagraphStyle
from .styles import resolve_paragraph_style


def add_field(
    paragraph,
    field_text: str,
    *,
    font_name: str = "Times New Roman",
    font_size_pt: float = 14.0,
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


def setup_headers_footers(
    doc,
    config: StyleConfig | None = None,
    *,
    all_sections: bool = True,
) -> None:
    """Настроить верхний/нижний колонтитул и нумерацию страниц согласно StyleConfig."""
    cfg = config or StyleConfig()
    header_style = resolve_paragraph_style(doc, ParagraphStyle.HEADER)

    sec0 = doc.sections[0]
    _clear_header_footer(sec0.first_page_header)
    _clear_header_footer(sec0.first_page_footer)
    _clear_header_footer(sec0.header)
    _clear_header_footer(sec0.footer)

    if cfg.page_number_pos is PageNumberPosition.BOTTOM_CENTER:
        p = sec0.footer.paragraphs[0]
        p.style = header_style
        p.text = ""
        add_field(p, "PAGE", font_name=cfg.font_body, font_size_pt=cfg.size_header_pt)
    else:
        p1 = sec0.header.paragraphs[0]
        p1.style = header_style
        p1.text = ""
        add_field(p1, "PAGE", font_name=cfg.font_body, font_size_pt=cfg.size_header_pt)
        if cfg.page_number_pos is PageNumberPosition.TOP_WITH_CODE and cfg.doc_code:
            p2 = sec0.header.add_paragraph(style=header_style)
            run = p2.add_run(cfg.doc_code)
            run.font.name = cfg.font_body
            run.font.size = Pt(cfg.size_header_pt)

    if all_sections:
        for sec in list(doc.sections)[1:]:
            sec.header.is_linked_to_previous = True
            sec.footer.is_linked_to_previous = True
            sec.first_page_header.is_linked_to_previous = True
            sec.first_page_footer.is_linked_to_previous = True
