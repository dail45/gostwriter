"""Настройка параметров страницы (формат А4/А3, поля, сноски) и word/settings.xml."""

from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from ..config import DocConfig


_FOOTNOTE_RESTART = {"each_page": "eachPage", "each_section": "eachSect", "continuous": "continuous"}


def configure_page_setup(
    doc,
    cfg: DocConfig,
    *,
    all_sections: bool = True,
    preserve_landscape: bool = True,
) -> None:
    """Настроить формат листа, поля и постраничный сброс сносок для одной или всех секций."""
    page = cfg.page
    margins = page.margins
    sections = list(doc.sections) if all_sections else [doc.sections[0]]

    for idx, section in enumerate(sections):
        is_landscape = (
            preserve_landscape
            and section.page_width is not None
            and section.page_height is not None
            and section.page_width > section.page_height
        )
        if is_landscape:
            section.page_width = Mm(page.height_mm)
            section.page_height = Mm(page.width_mm)
        else:
            section.page_width = Mm(page.width_mm)
            section.page_height = Mm(page.height_mm)

        section.top_margin = Mm(margins.top_mm)
        section.bottom_margin = Mm(margins.bottom_mm)
        section.left_margin = Mm(margins.left_mm)
        section.right_margin = Mm(margins.right_mm)
        section.gutter = Mm(margins.gutter_mm)
        section.header_distance = Mm(page.header_distance_mm)
        section.footer_distance = Mm(page.footer_distance_mm)

        # Особый колонтитул первой страницы применяется к титульной секции
        section.different_first_page_header_footer = (
            page.different_first_page if idx == 0 else False
        )

        restart = _FOOTNOTE_RESTART.get(cfg.word.restart_footnotes) if cfg.word.restart_footnotes else None
        if restart is not None:
            sectPr = section._sectPr
            fnPr = sectPr.find(qn("w:footnotePr"))
            if fnPr is None:
                fnPr = OxmlElement("w:footnotePr")
                sectPr.append(fnPr)
            nr = fnPr.find(qn("w:numRestart"))
            if nr is None:
                nr = OxmlElement("w:numRestart")
                fnPr.append(nr)
            nr.set(qn("w:val"), restart)


def configure_settings(doc, cfg: DocConfig) -> None:
    """Настроить автопереносы, автообновление полей и шаг табуляции в word/settings.xml."""
    word = cfg.word
    settings = doc.settings.element

    auto_hyp = settings.find(qn("w:autoHyphenation"))
    if word.auto_hyphenation:
        if auto_hyp is None:
            settings.append(OxmlElement("w:autoHyphenation"))
        hz = settings.find(qn("w:hyphenationZone"))
        if hz is None:
            hz = OxmlElement("w:hyphenationZone")
            settings.append(hz)
        hz.set(qn("w:val"), str(word.hyphenation_zone_dxa))

        chl = settings.find(qn("w:consecutiveHyphenLimit"))
        if chl is None:
            chl = OxmlElement("w:consecutiveHyphenLimit")
            settings.append(chl)
        chl.set(qn("w:val"), str(word.consecutive_hyphen_limit))
    elif auto_hyp is not None:
        settings.remove(auto_hyp)

    if word.update_fields_on_open:
        uf = settings.find(qn("w:updateFields"))
        if uf is None:
            uf = OxmlElement("w:updateFields")
            settings.append(uf)
        uf.set(qn("w:val"), "true")

    dts = settings.find(qn("w:defaultTabStop"))
    if dts is None:
        dts = OxmlElement("w:defaultTabStop")
        settings.append(dts)
    dts.set(qn("w:val"), str(cfg.resolve_anchor(word.default_tab)))
