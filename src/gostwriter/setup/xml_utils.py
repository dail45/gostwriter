"""Низкоуровневые OOXML-утилиты для настройки стилей, абзацев, границ и таблиц."""

from __future__ import annotations

from typing import TYPE_CHECKING

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from lxml import etree

if TYPE_CHECKING:
    from ..config.primitives import BorderLine

BLACK = RGBColor(0, 0, 0)
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

_PPR_ORDER = {
    tag: idx
    for idx, tag in enumerate([
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
        "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
        "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
        "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
        "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
        "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
        "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    ])
}

_RPR_ORDER = {
    tag: idx
    for idx, tag in enumerate([
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
        "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
        "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
        "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
        "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
    ])
}


def make_el(tag: str, attrs: dict[str, object] | None = None) -> OxmlElement:
    """Создать OxmlElement с указанными атрибутами."""
    el = OxmlElement(tag)
    if attrs:
        for k, v in attrs.items():
            el.set(qn(k) if ":" in k else k, str(v))
    return el


def set_fonts(rPr, font_name: str) -> None:
    """Задать единую гарнитуру для всех диапазонов символов (ascii, hAnsi, eastAsia, cs)."""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), font_name)


def set_lang(rPr, val: str) -> None:
    """Задать язык проверки орфографии и переносов в rPr."""
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), val)
    lang.set(qn("w:eastAsia"), val)
    lang.set(qn("w:bidi"), "ar-SA")


def set_sz(rPr, pt: float) -> None:
    """Задать кегль в пунктах (внутри OOXML в половинах пункта)."""
    val = str(round(pt * 2))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), val)


def set_color(rPr, hex_color: str) -> None:
    """Задать цвет текста в формате RRGGBB."""
    c = rPr.find(qn("w:color"))
    if c is None:
        c = OxmlElement("w:color")
        rPr.append(c)
    c.set(qn("w:val"), hex_color)


def set_char_spacing(rPr, twips: int) -> None:
    """Задать разрядку символов (w:spacing, в двадцатых долях пункта)."""
    sp = rPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        rPr.append(sp)
    sp.set(qn("w:val"), str(twips))


def set_val_xml(parent, tag: str, val: str) -> None:
    """Задать дочерний тег с единственным атрибутом w:val (u, vertAlign и т. п.)."""
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    el.set(qn("w:val"), val)


def set_bool_xml(parent, tag: str, val: bool | None) -> None:
    """Задать булев дочерний тег OOXML (отсутствие w:val означает true, w:val='0' — false)."""
    if val is None:
        return
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    if val:
        if qn("w:val") in el.attrib:
            del el.attrib[qn("w:val")]
    else:
        el.set(qn("w:val"), "0")


def set_outline_lvl(pPr, lvl: int) -> None:
    """Установить уровень структуры (0..8 для TOC, 9 — вне оглавления)."""
    el = pPr.find(qn("w:outlineLvl"))
    if el is None:
        el = OxmlElement("w:outlineLvl")
        pPr.append(el)
    el.set(qn("w:val"), str(lvl))


def set_numpr(pPr, num_id: int, ilvl: int = 0) -> None:
    """Привязать абзац или стиль к конкретному экземпляру нумерации Word (ilvl строго перед numId)."""
    numPr = pPr.find(qn("w:numPr"))
    if numPr is not None:
        pPr.remove(numPr)
    numPr = OxmlElement("w:numPr")
    ilvl_el = OxmlElement("w:ilvl")
    ilvl_el.set(qn("w:val"), str(ilvl))
    numPr.append(ilvl_el)
    numId_el = OxmlElement("w:numId")
    numId_el.set(qn("w:val"), str(num_id))
    numPr.append(numId_el)
    pPr.append(numPr)
    order_ppr(pPr)


def clear_numpr(pPr) -> None:
    """Удалить numPr из свойств абзаца (например, чтобы стиль наследовал его от базы)."""
    numPr = pPr.find(qn("w:numPr"))
    if numPr is not None:
        pPr.remove(numPr)


def set_tabs(pPr, tabs: list[tuple]) -> None:
    """Установить позиции табуляции из списка кортежей `(val, pos_dxa)` или `(val, pos_dxa, leader)`."""
    tabs_el = pPr.find(qn("w:tabs"))
    if tabs_el is not None:
        pPr.remove(tabs_el)
    tabs_el = OxmlElement("w:tabs")
    for item in tabs:
        val, pos = item[0], item[1]
        leader = item[2] if len(item) > 2 else None
        t = OxmlElement("w:tab")
        t.set(qn("w:val"), val)
        t.set(qn("w:pos"), str(pos))
        if leader:
            t.set(qn("w:leader"), leader)
        tabs_el.append(t)
    pPr.append(tabs_el)
    order_ppr(pPr)


def set_shading(el_pr, fill_hex: str) -> None:
    """Задать фоновую заливку абзаца или фрагмента."""
    shd = el_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        el_pr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)


def set_p_borders(pPr, borders: dict[str, "BorderLine"]) -> None:
    """Нарисовать рамку абзаца по данным ``ParaProps.borders`` (порядок сторон в XML: top, left, bottom, right)."""
    pbdr = pPr.find(qn("w:pBdr"))
    if pbdr is not None:
        pPr.remove(pbdr)
    pbdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        line = borders.get(side)
        if line is None:
            continue
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), line.style)
        b.set(qn("w:sz"), str(line.size_eighths))
        b.set(qn("w:space"), str(line.space_pt))
        b.set(qn("w:color"), line.color)
        pbdr.append(b)
    pPr.append(pbdr)


def suppress_paragraph_hyphens(paragraph, suppress: bool = True) -> None:
    """Включить или отключить автоперенос слов для конкретного абзаца."""
    pPr = paragraph._p.get_or_add_pPr()
    set_bool_xml(pPr, "w:suppressAutoHyphens", suppress)
    order_ppr(pPr)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    """Задать индивидуальные границы ячейки таблицы."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is not None:
        tcPr.remove(tcBorders)
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        el = OxmlElement(f"w:{side}")
        val, sz, color = spec
        el.set(qn("w:val"), val)
        if val not in ("nil", "none"):
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_table_borders(
    table,
    top=("single", 4, "000000"),
    bottom=("single", 4, "000000"),
    left=("single", 4, "000000"),
    right=("single", 4, "000000"),
    insideH=("single", 4, "000000"),
    insideV=("single", 4, "000000"),
) -> None:
    """Задать общую сетку границ таблицы."""
    tblPr = table._tbl.tblPr
    tb = tblPr.find(qn("w:tblBorders"))
    if tb is not None:
        tblPr.remove(tb)
    tb = OxmlElement("w:tblBorders")
    for side, spec in (
        ("top", top),
        ("left", left),
        ("bottom", bottom),
        ("right", right),
        ("insideH", insideH),
        ("insideV", insideV),
    ):
        el = OxmlElement(f"w:{side}")
        val, sz, color = spec
        el.set(qn("w:val"), val)
        if val not in ("nil", "none"):
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tb.append(el)
    tblPr.append(tb)


def set_table_cell_margins(table, top: int = 40, bottom: int = 40, left: int = 100, right: int = 100) -> None:
    """Задать внутренние поля ячеек таблицы в dxa."""
    tblPr = table._tbl.tblPr
    cm = tblPr.find(qn("w:tblCellMar"))
    if cm is not None:
        tblPr.remove(cm)
    cm = OxmlElement("w:tblCellMar")
    for side, w in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(w))
        el.set(qn("w:type"), "dxa")
        cm.append(el)
    tblPr.append(cm)


def _order_el(parent, order_map: dict[str, int]) -> None:
    children = list(parent)
    if len(children) <= 1:
        return
    children.sort(key=lambda el: order_map.get(etree.QName(el).localname, 999))
    for ch in children:
        parent.remove(ch)
        parent.append(ch)


def order_ppr(pPr) -> None:
    """Упорядочить дочерние элементы w:pPr по схеме ECMA-376."""
    _order_el(pPr, _PPR_ORDER)


def order_rpr(rPr) -> None:
    """Упорядочить дочерние элементы w:rPr по схеме ECMA-376."""
    _order_el(rPr, _RPR_ORDER)
