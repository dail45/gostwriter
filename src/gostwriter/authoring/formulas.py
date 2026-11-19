"""Конструктор математических формул OMML (<m:oMath>) и автогенератор экспликаций ('где ...')."""

from __future__ import annotations

from typing import Sequence

from docx.oxml import parse_xml

from ..enums import ParagraphStyle
from ..setup.xml_utils import M_NS, W_NS
from ._context import unwrap_doc
from .text import Span, TextContent, add_text


def _omml_wrap(inner_xml: str):
    return parse_xml(
        f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{inner_xml}</m:oMath>'
    )


def omml_run(text: str, style_italic: bool = True, sz: int = 28, font_name: str = "Cambria Math") -> str:
    """Создать математический фрагмент OMML (`sty="p"` для прямого начертания)."""
    sty_xml = "" if style_italic else '<m:rPr><m:sty m:val="p"/></m:rPr>'
    return (
        f"<m:r>{sty_xml}"
        f'<w:rPr><w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        f"<m:t>{text}</m:t></m:r>"
    )


def omml_frac(num_xml: str, den_xml: str) -> str:
    """Дробь OMML."""
    return f"<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>"


def omml_sup(base_xml: str, sup_xml: str) -> str:
    """Верхний индекс / степень OMML."""
    return f"<m:sSup><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>"


def omml_sub(base_xml: str, sub_xml: str) -> str:
    """Нижний индекс OMML."""
    return f"<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>"


def omml_sub_sup(base_xml: str, sub_xml: str, sup_xml: str) -> str:
    """Одновременный нижний и верхний индекс OMML."""
    return f"<m:sSubSup><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup></m:sSubSup>"


def omml_rad(inner_xml: str) -> str:
    """Квадратный корень OMML."""
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{inner_xml}</m:e></m:rad>'


def omml_delim(inner_xml: str, beg: str = "(", end: str = ")") -> str:
    """Скобки с автовысотой OMML."""
    return f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{inner_xml}</m:e></m:d>'


def omml_nary(chr_val: str, sub_xml: str, sup_xml: str, expr_xml: str) -> str:
    """Большой оператор с пределами (интеграл, сумма, произведение)."""
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{chr_val}"/><m:limLoc m:val="subSup"/></m:naryPr>'
        f"<m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup><m:e>{expr_xml}</m:e></m:nary>"
    )


def omml_eqarr(rows_xml: Sequence[str]) -> str:
    """Массив выровненных формул / система уравнений OMML."""
    es = "".join(f"<m:e>{r}</m:e>" for r in rows_xml)
    return f"<m:eqArr>{es}</m:eqArr>"


def add_explication(doc, items: Sequence[tuple[TextContent, str]]) -> list:
    """
    Вставить блок расшифровки символов ('где ...') стилем ParagraphStyle.EXPLICATION
    с автоматическим подставлением тире из StyleConfig и знаков ';' / '.' в конце.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    items_list = list(items)
    if not items_list:
        return []
    dash = cfg.dash_char
    created = []
    for idx, (symbol, desc) in enumerate(items_list):
        is_last = idx == len(items_list) - 1
        prefix = "где\t" if idx == 0 else "\t"
        suffix = "" if desc.endswith((".", ";")) else ("." if is_last else ";")
        if isinstance(symbol, str):
            content: TextContent = f"{prefix}{symbol}\t{dash}\t{desc}{suffix}"
        elif isinstance(symbol, Span):
            content = [prefix, symbol, f"\t{dash}\t{desc}{suffix}"]
        else:
            content = [prefix, *symbol, f"\t{dash}\t{desc}{suffix}"]
        created.append(add_text(doc, content, style=ParagraphStyle.EXPLICATION))
    return created


def add_formula(
    doc,
    omath_inner_xml: str,
    number_str: str | None = None,
    punct: str = "",
    *,
    explication: Sequence[tuple[TextContent, str]] | None = None,
    style: ParagraphStyle = ParagraphStyle.FORMULA,
):
    """
    Вставить центрированную формулу OMML с правым номером в скобках
    и опциональной автоматической экспликацией ('где ...').
    """
    if explication and punct == "":
        punct = ","
    p = add_text(doc, "", style=style)
    p.add_run("\t")
    p._p.append(_omml_wrap(omath_inner_xml))
    if punct:
        p.add_run(punct)
    if number_str:
        p.add_run(f"\t({number_str})")
    if explication:
        add_explication(doc, explication)
    return p


def add_formula_paragraph(doc, omath_inner_xml: str, number_str: str | None = None, punct: str = "", style_name=ParagraphStyle.FORMULA):
    """Алиас обратной совместимости для add_formula()."""
    return add_formula(doc, omath_inner_xml, number_str=number_str, punct=punct, style=style_name)
