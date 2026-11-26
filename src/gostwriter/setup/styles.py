"""Запись системы стилей Word строго по данным ``DocConfig.styles``, очистка галереи экспресс-стилей и резолвер стилей."""

from __future__ import annotations

from typing import Any

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from ..config import CharacterStyleDef, DocConfig, ParagraphStyleDef, RunProps
from ..enums import BuiltinParagraphStyle, CharacterStyle, ParagraphStyle
from .xml_utils import (
    clear_numpr,
    order_ppr,
    order_rpr,
    set_bool_xml,
    set_char_spacing,
    set_color,
    set_fonts,
    set_lang,
    set_numpr,
    set_outline_lvl,
    set_p_borders,
    set_shading,
    set_sz,
    set_tabs,
    set_val_xml,
)

_ALIGNMENT = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
_LINE_RULE = {"exact": WD_LINE_SPACING.EXACTLY, "at_least": WD_LINE_SPACING.AT_LEAST}


# --------------------------------------------------------------------------------------
# Резолверы стилей документа
# --------------------------------------------------------------------------------------


def _config_of(doc, cfg: DocConfig | None) -> DocConfig | None:
    return cfg if cfg is not None else getattr(doc, "_gostwriter_config", None)


def resolve_paragraph_style(doc, style: ParagraphStyle | BuiltinParagraphStyle | str, cfg: DocConfig | None = None):
    """Найти абзацный стиль в документе по ключу конфигурации, Enum или отображаемому имени Word."""
    candidates: list[str] = []
    cfg = _config_of(doc, cfg)
    if cfg is not None:
        try:
            sdef = cfg.styles.paragraph.get(cfg.styles.key_of(style))
        except KeyError:
            sdef = None
        if sdef is not None:
            candidates.append(sdef.name)

    if isinstance(style, ParagraphStyle):
        candidates += [style.value, style.display_name]
    elif isinstance(style, BuiltinParagraphStyle):
        candidates.append(style.value)
    else:
        raw = str(style).strip()
        if raw.lower() in {"обычный", "normal"}:
            candidates += ["Normal", "Обычный"]
        else:
            candidates.append(raw)

    for name in candidates:
        try:
            return doc.styles[name]
        except KeyError:
            continue
    raise KeyError(f"Абзацный стиль {style!r} не найден в документе.")


def resolve_character_style(doc, style: CharacterStyle | str, cfg: DocConfig | None = None):
    """Найти символьный стиль в документе по ключу конфигурации, Enum или отображаемому имени Word."""
    cfg = _config_of(doc, cfg)
    if cfg is not None:
        try:
            cdef = cfg.styles.character.get(cfg.styles.key_of(style))
        except KeyError:
            cdef = None
        if cdef is not None:
            try:
                return doc.styles[cdef.name]
            except KeyError:
                pass
    name = style.value if isinstance(style, CharacterStyle) else str(style).strip()
    return doc.styles[name]


# --------------------------------------------------------------------------------------
# Запись свойств
# --------------------------------------------------------------------------------------


def _apply_run_props(rPr, run: RunProps, *, complex_script: bool) -> None:
    """Записать ``RunProps`` в ``w:rPr``; ``None`` — не писать. ``complex_script`` — парные ``bCs``/``iCs``."""
    if run.font is not None:
        set_fonts(rPr, run.font)
    if run.size_pt is not None:
        set_sz(rPr, run.size_pt)
    if run.color is not None:
        set_color(rPr, run.color)
    if run.lang is not None:
        set_lang(rPr, run.lang)
    set_bool_xml(rPr, "w:b", run.bold)
    if complex_script:
        set_bool_xml(rPr, "w:bCs", run.bold)
    set_bool_xml(rPr, "w:i", run.italic)
    if complex_script:
        set_bool_xml(rPr, "w:iCs", run.italic)
    set_bool_xml(rPr, "w:caps", run.all_caps)
    set_bool_xml(rPr, "w:smallCaps", run.small_caps)
    if run.underline is not None:
        set_val_xml(rPr, "w:u", "single" if run.underline else "none")
    if run.superscript is not None:
        set_val_xml(rPr, "w:vertAlign", "superscript" if run.superscript else "baseline")
    if run.spacing_twips is not None:
        set_char_spacing(rPr, run.spacing_twips)


def _get_or_add(style_el, tag: str):
    el = style_el.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        style_el.append(el)
    return el


def _apply_paragraph_def(style, sdef: ParagraphStyleDef, cfg: DocConfig, num_id_map: dict[str, int]) -> None:
    """Записать определение абзацного стиля «как есть» (без слияния по ``base``)."""
    style.quick_style = sdef.gallery
    style.priority = sdef.priority
    style.hidden = sdef.hidden
    style.unhide_when_used = sdef.unhide_when_used

    st_el = style._element
    pPr = _get_or_add(st_el, "w:pPr")
    rPr = _get_or_add(st_el, "w:rPr")

    _apply_run_props(rPr, sdef.run, complex_script=True)

    para = sdef.para
    pf = style.paragraph_format
    if para.align is not None:
        pf.alignment = _ALIGNMENT[para.align]
    pf.left_indent = Cm(para.left_cm) if para.left_cm is not None else None
    pf.right_indent = Cm(para.right_cm) if para.right_cm is not None else None
    pf.first_line_indent = Cm(para.first_line_cm) if para.first_line_cm is not None else None
    if para.first_line_cm is None and para.left_cm is None and para.right_cm is None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            pPr.remove(ind)
    if para.space_before_pt is not None:
        pf.space_before = Pt(para.space_before_pt)
    if para.space_after_pt is not None:
        pf.space_after = Pt(para.space_after_pt)
    if para.line_spacing is not None:
        rule = _LINE_RULE.get(para.line_rule or "auto")
        if rule is None:
            pf.line_spacing = para.line_spacing
        else:
            pf.line_spacing = Pt(para.line_spacing)
            pf.line_spacing_rule = rule
    if para.keep_next is not None:
        pf.keep_with_next = para.keep_next
    if para.keep_lines is not None:
        pf.keep_together = para.keep_lines
    if para.page_break_before is not None:
        pf.page_break_before = para.page_break_before
    if para.widow_control is not None:
        pf.widow_control = para.widow_control

    set_bool_xml(pPr, "w:suppressAutoHyphens", para.suppress_hyphens)
    set_bool_xml(pPr, "w:contextualSpacing", para.contextual_spacing)

    if para.outline_level is not None:
        set_outline_lvl(pPr, para.outline_level)
    ref = sdef.numbering
    if ref is None:
        clear_numpr(pPr)
    else:
        set_numpr(pPr, _num_id(cfg, num_id_map, ref.numbering), ref.level)

    if para.tabs is not None:
        set_tabs(
            pPr,
            [
                (tab.kind, cfg.resolve_anchor(tab.pos), None if tab.leader == "none" else tab.leader)
                for tab in para.tabs
            ],
        )
    else:
        tabs_el = pPr.find(qn("w:tabs"))
        if tabs_el is not None:
            pPr.remove(tabs_el)
    if para.shading:
        set_shading(pPr, para.shading)
    if para.borders:
        set_p_borders(pPr, para.borders)

    order_ppr(pPr)
    order_rpr(rPr)


def _apply_character_def(style, cdef: CharacterStyleDef) -> None:
    style.quick_style = cdef.gallery
    style.priority = cdef.priority
    rPr = _get_or_add(style._element, "w:rPr")
    _apply_run_props(rPr, cdef.run, complex_script=False)
    order_rpr(rPr)


def _num_id(cfg: DocConfig, num_id_map: dict[str, int], numbering_key: str) -> int:
    nid = num_id_map.get(numbering_key)
    return int(nid if nid is not None else cfg.numbering[numbering_key].abstract_id)


# --------------------------------------------------------------------------------------
# Очистка галереи и docDefaults
# --------------------------------------------------------------------------------------


def _hide_builtin_quick_styles(doc) -> None:
    """Скрыть встроенные стили Microsoft из галереи экспресс-стилей (оставить только Normal + наши)."""
    styles_el = doc.styles._element
    ls = styles_el.find(qn("w:latentStyles"))
    if ls is not None:
        ls.set(qn("w:defQFormat"), "0")
        for lsd in ls:
            if qn("w:qFormat") in lsd.attrib:
                lsd.set(qn("w:qFormat"), "1" if lsd.attrib.get(qn("w:name")) == "Normal" else "0")
    for st in list(styles_el):
        if st.tag.endswith("}style") and st.attrib.get(qn("w:customStyle")) != "1":
            qf = st.find(qn("w:qFormat"))
            if qf is not None:
                st.remove(qf)


def _clean_builtin_list_numpr(doc) -> None:
    """
    Очистить numPr у встроенных стилей Microsoft Word (List Bullet, List Number и т.п.),
    унаследованных от default-шаблона python-docx, чтобы исключить конфликт numId
    с нашими экспресс-стилями списков.
    """
    styles_el = doc.styles._element
    for st in list(styles_el):
        if st.tag.endswith("}style") and st.attrib.get(qn("w:customStyle")) != "1":
            sid = st.attrib.get(qn("w:styleId"), "")
            if sid.startswith("Heading"):
                continue
            pPr = st.find(qn("w:pPr"))
            if pPr is not None:
                numPr = pPr.find(qn("w:numPr"))
                if numPr is not None:
                    pPr.remove(numPr)


def _configure_doc_defaults(doc, cfg: DocConfig) -> None:
    styles_el = doc.styles._element
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is None:
        return
    rPrDef = dd.find(qn("w:rPrDefault"))
    if rPrDef is None:
        rPrDef = OxmlElement("w:rPrDefault")
        dd.insert(0, rPrDef)
    rPr = rPrDef.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rPrDef.append(rPr)
    _apply_run_props(rPr, cfg.styles.doc_defaults, complex_script=False)
    order_rpr(rPr)


# --------------------------------------------------------------------------------------
# Общий писатель
# --------------------------------------------------------------------------------------


def _lookup(doc, name: str):
    try:
        return doc.styles[name]
    except KeyError:
        return None


def _set_next(style, sdef: ParagraphStyleDef, obj_of) -> None:
    """``w:next`` на другой стиль (``"self"`` обрабатывается отдельно)."""
    if sdef.next is None or sdef.next == "self":
        return
    target = obj_of(sdef.next)
    if target is not None:
        style.next_paragraph_style = target


def build_all_styles(
    doc,
    cfg: DocConfig,
    *,
    num_id_map: dict[str, int],
    only_missing_custom: bool = False,
) -> None:
    """
    Записать стили документа строго по ``cfg.styles`` (docDefaults, абзацные, затем символьные).

    Встроенные стили Word (``builtin=True``) ищутся в документе (при отсутствии создаются как builtin), собственные —
    создаются с ``name`` и ``style_id``. При ``only_missing_custom=True`` создаются только отсутствующие
    пользовательские стили (существующие Normal, Heading 1..9, toc и текущая галерея стилей не трогаются).
    """
    sheet = cfg.styles

    if not only_missing_custom:
        if cfg.word.clean_quick_styles:
            _hide_builtin_quick_styles(doc)
        _clean_builtin_list_numpr(doc)
        _configure_doc_defaults(doc, cfg)

    # Проход 1: найти/создать стили (порядок словаря = порядок создания в styles.xml), чтобы base/next не зависели
    # от порядка определений.
    objs: dict[str, Any] = {}
    created: set[str] = set()
    for key, sdef in sheet.paragraph.items():
        style = _lookup(doc, sdef.name)
        if style is None:
            if sdef.builtin:
                if only_missing_custom:
                    continue
                style = doc.styles.add_style(sdef.name, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
            else:
                style = doc.styles.add_style(sdef.name, WD_STYLE_TYPE.PARAGRAPH)
                style.style_id = sdef.style_id
            created.add(key)
        objs[key] = style

    def _base_obj(base_key: str | None):
        if base_key is None:
            return None
        return objs.get(base_key)

    # Проход 2: свойства абзацных стилей
    for key, sdef in sheet.paragraph.items():
        style = objs.get(key)
        if style is None:
            continue
        if sdef.builtin:
            if only_missing_custom:
                continue
            base = _base_obj(sdef.base)
            if base is not None:
                style.base_style = base
            _set_next(style, sdef, _base_obj)
            _apply_paragraph_def(style, sdef, cfg, num_id_map)
            continue

        if only_missing_custom and key not in created:
            # Существующий стиль: не трогаем, лишь возвращаем numPr спискам, у которых схема не привязана к pStyle
            ref = sdef.numbering
            ndef = cfg.numbering.get(ref.numbering) if ref is not None else None
            if ndef is not None and ndef.levels and ndef.levels[0].style is None:
                pPr = style._element.find(qn("w:pPr"))
                if pPr is not None and pPr.find(qn("w:numPr")) is None:
                    set_numpr(pPr, _num_id(cfg, num_id_map, ref.numbering), ref.level)
        else:
            base = _base_obj(sdef.base)
            if base is not None:
                style.base_style = base
            _apply_paragraph_def(style, sdef, cfg, num_id_map)
            _set_next(style, sdef, _base_obj)

        if sdef.next == "self":
            if not (only_missing_custom and style.next_paragraph_style == style):
                style.next_paragraph_style = style

    # Символьные стили
    for key, cdef in sheet.character.items():
        style = _lookup(doc, cdef.name)
        if style is None:
            style = doc.styles.add_style(cdef.name, WD_STYLE_TYPE.CHARACTER)
            style.style_id = cdef.style_id
        elif only_missing_custom:
            continue
        if cdef.base is not None and cdef.base in sheet.character:
            base_style = _lookup(doc, sheet.character[cdef.base].name)
            if base_style is not None:
                style.base_style = base_style
        _apply_character_def(style, cdef)
