"""Конструктор математических формул OMML (<m:oMath>) и автогенератор экспликаций ('где ...')."""

from __future__ import annotations

import re
from collections.abc import Sequence
from typing import Any

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

from ..config.elements import DikLayout, FormulaSpec
from ..setup.xml_utils import M_NS, W_NS, order_ppr, set_tabs
from ._context import unwrap_doc
from ._util import JC_VALUES
from .text import Span, TextContent, add_text


def _omml_wrap(inner_xml: str):
    return parse_xml(
        f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{inner_xml}</m:oMath>'
    )


def omml_run(text: str, style_italic: bool = True, sz: int | None = None, font_name: str | None = None) -> str:
    """Создать математический фрагмент OMML (`sty="p"` для прямого начертания).

    ``sz`` (в half-points) и ``font_name`` по умолчанию берутся из ``FormulaSpec`` (``omml_size_half_points``,
    ``omml_font``); для конфига документа передавайте значения из ``cfg.elements.formula`` явно.
    """
    defaults = FormulaSpec()
    if sz is None:
        sz = defaults.omml_size_half_points
    if font_name is None:
        font_name = defaults.omml_font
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


def _char_visible_len(ch: str, is_sub_or_sup: bool = False, layout: DikLayout | None = None) -> float:
    """Оценка ширины символа относительно средней ширины знака Times New Roman."""
    lay = layout if layout is not None else DikLayout()
    if ch in lay.script_chars:
        is_sub_or_sup = True

    if ch in lay.narrow_chars:
        base = lay.narrow_width
    elif ch in lay.medium_chars:
        base = lay.medium_width
    elif ch in lay.wide_chars:
        base = lay.wide_width
    elif ch.isupper():
        base = lay.upper_width
    else:
        base = lay.default_width

    return base * lay.script_factor if is_sub_or_sup else base


def _extract_symbol_visible_len(symbol: Any, layout: DikLayout | None = None) -> float:
    """
    Возвращает оценку «видимой длины» символа в условных символах.
    Поддерживает str, Span, (text, opts), OMML / XML-строки и последовательности.
    """
    if isinstance(symbol, str):
        if "<" in symbol and ">" in symbol:
            symbol = re.sub(r"<[^>]+>", "", symbol)
        return sum(_char_visible_len(ch, False, layout) for ch in symbol)
    if isinstance(symbol, Span):
        is_sub_or_sup = bool(symbol.sub or symbol.sup)
        return sum(_char_visible_len(ch, is_sub_or_sup, layout) for ch in symbol.text)
    if hasattr(symbol, "itertext"):
        text = "".join(symbol.itertext())
        return sum(_char_visible_len(ch, False, layout) for ch in text)
    if isinstance(symbol, (tuple, list)):
        if len(symbol) == 2 and isinstance(symbol[0], str) and isinstance(symbol[1], dict):
            is_sub_or_sup = bool(symbol[1].get("sub") or symbol[1].get("sup"))
            return sum(_char_visible_len(ch, is_sub_or_sup, layout) for ch in symbol[0])
        return sum(_extract_symbol_visible_len(s, layout) for s in symbol)
    return float(len(str(symbol)))


def _calc_dik_where_tabs_dxa(
    symbols: Sequence[Any], font_pt: float, layout: DikLayout | None = None
) -> tuple[int, int]:
    """
    Считает (pos_dash_end, pos_desc) в dxa для блока «где» по методичке Дика:
    - tab 1 (right) = pos_dash_end: правый край связки «{sym} —»
    - tab 2 (left)  = pos_desc:     начало текста описания и висячий отступ переноса
    Коэффициенты эвристики — ``DikLayout`` (``cfg.elements.formula.explication.dik``).
    """
    if not symbols:
        return 0, 0

    lay = layout if layout is not None else DikLayout()
    char_w = font_pt * 20 * lay.char_width_factor
    gde_w = int(lay.label_width_chars * char_w)            # «где » + минимальный зазор до 1-го символа
    dash_w = int(font_pt * 20 * lay.dash_width_factor)     # « —»
    space_after_dash = int(font_pt * 20 * lay.space_after_dash_factor)

    first_len = _extract_symbol_visible_len(symbols[0], lay)
    max_other_len = max(
        (_extract_symbol_visible_len(s, lay) for s in symbols[1:]),
        default=0.0,
    )

    first_row_need = gde_w + int(first_len * char_w)
    other_rows_need = int(max_other_len * char_w)

    pos_dash_end = max(first_row_need, other_rows_need) + dash_w
    pos_desc = pos_dash_end + space_after_dash
    return pos_dash_end, pos_desc


def _is_single_symbol(symbol: Any) -> bool:
    """Символ — один фрагмент (Span или пара (текст, опции)), а не последовательность сегментов."""
    return isinstance(symbol, Span) or (
        isinstance(symbol, (tuple, list))
        and len(symbol) == 2
        and isinstance(symbol[0], str)
        and isinstance(symbol[1], dict)
    )


def add_explication(
    doc,
    items: Sequence[tuple[TextContent, str]],
    *,
    font_pt: float | None = None,
) -> list:
    """
    Вставить блок расшифровки символов ('где ...') стилем ``formula.explication.style``
    с автоматическим подставлением тире из конфига и знаков ';' / '.' в конце.

    ``explication.mode == "tabs"``: табуляции и отступы заданы в стиле.
    ``explication.mode == "dik_dynamic"`` (методичка Д.И. Дика, 2018): символы выравниваются вправо к тире
    динамической правой табуляцией и висячим отступом, рассчитанными по ширине символов.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    items_list = list(items)
    if not items_list:
        return []
    spec = cfg.elements.formula.explication
    dash = cfg.dash_char
    dynamic = spec.mode == "dik_dynamic"

    pos_dash_end = pos_desc = 0
    if dynamic:
        effective_font_pt = font_pt if font_pt is not None else cfg.basics.size_body_pt
        pos_dash_end, pos_desc = _calc_dik_where_tabs_dxa(
            [it[0] for it in items_list],
            effective_font_pt,
            spec.dik,
        )

    created = []
    for idx, (symbol, desc) in enumerate(items_list):
        is_last = idx == len(items_list) - 1
        prefix = spec.first_prefix.format(label=spec.label) if idx == 0 else spec.next_prefix
        if desc.endswith(tuple(spec.punct_keep_endings)):
            suffix = ""
        else:
            suffix = spec.punct_last if is_last else spec.punct_separator
        tail = f"{spec.after_symbol.format(dash=dash)}{desc}{suffix}"

        if isinstance(symbol, str):
            content: TextContent = f"{prefix}{symbol}{tail}"
        elif _is_single_symbol(symbol):
            content = [prefix, symbol, tail]
        else:
            content = [prefix, *symbol, tail]

        keep_next = True if (spec.keep_with_next_rows and not is_last) else None
        p = add_text(doc, content, style=spec.style, keep_with_next=keep_next)
        created.append(p)
        if not dynamic:
            continue

        pPr = p._p.get_or_add_pPr()

        # Динамические табуляторы: tab 1 (right) = pos_dash_end, tab 2 (left) = pos_desc
        set_tabs(pPr, [(spec.dik.first_tab_kind, pos_dash_end), (spec.dik.second_tab_kind, pos_desc)])

        # Висячий отступ переноса: left == hanging == pos_desc
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            pPr.remove(ind)
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), str(pos_desc))
        ind.set(qn("w:hanging"), str(pos_desc))
        pPr.append(ind)

        # Выравнивание (по ширине)
        jc = pPr.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            pPr.append(jc)
        jc.set(qn("w:val"), JC_VALUES[spec.dik.align])

        order_ppr(pPr)

    return created


def add_formula(
    doc,
    omath_inner_xml: str,
    number_str: str | None = None,
    punct: str = "",
    *,
    explication: Sequence[tuple[TextContent, str]] | None = None,
    style=None,
    font_pt: float | None = None,
):
    """
    Вставить центрированную формулу OMML с правым номером в скобках
    и опциональной автоматической экспликацией ('где ...').

    ``style`` — ключ/Enum/имя стиля (None — ``cfg.elements.formula.style``); номер — по ``number_template``.
    """
    _raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    spec = cfg.elements.formula
    if explication and punct == "":
        punct = spec.auto_punct
    p = add_text(doc, "", style=style if style is not None else spec.style)
    p.add_run("\t")
    p._p.append(_omml_wrap(omath_inner_xml))
    if punct:
        p.add_run(punct)
    if number_str:
        p.add_run("\t" + spec.number_template.format(num=number_str))
    if explication:
        add_explication(doc, explication, font_pt=font_pt)
    return p


def add_formula_paragraph(
    doc,
    omath_inner_xml: str,
    number_str: str | None = None,
    punct: str = "",
    style_name=None,
    *,
    font_pt: float | None = None,
):
    """Алиас обратной совместимости для add_formula()."""
    return add_formula(doc, omath_inner_xml, number_str=number_str, punct=punct, style=style_name, font_pt=font_pt)
