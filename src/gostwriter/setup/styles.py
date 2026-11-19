"""Регистрация системы стилей, очистка галереи экспресс-стилей Word и резолвер стилей."""

from __future__ import annotations

from typing import Any

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from ..config import StyleConfig
from ..enums import (
    BuiltinParagraphStyle,
    CharacterStyle,
    ParagraphStyle,
    StandardPreset,
)
from .numbering import AbstractNumId
from .xml_utils import (
    clear_numpr,
    order_ppr,
    order_rpr,
    set_bool_xml,
    set_color,
    set_fonts,
    set_lang,
    set_numpr,
    set_outline_lvl,
    set_p_borders,
    set_shading,
    set_sz,
    set_tabs,
)


def resolve_paragraph_style(doc, style: ParagraphStyle | BuiltinParagraphStyle | str):
    """Найти абзацный стиль в документе по Enum или отображаемому имени."""
    if isinstance(style, ParagraphStyle):
        candidates = [style.value, style.display_name]
    elif isinstance(style, BuiltinParagraphStyle):
        candidates = [style.value]
    else:
        raw = str(style).strip()
        if raw.lower() in {"обычный", "normal"}:
            candidates = ["Normal", "Обычный"]
        else:
            candidates = [raw]

    for name in candidates:
        try:
            return doc.styles[name]
        except KeyError:
            continue
    raise KeyError(f"Абзацный стиль {style!r} не найден в документе.")


def resolve_character_style(doc, style: CharacterStyle | str):
    """Найти символьный стиль в документе по Enum или отображаемому имени."""
    name = style.value if isinstance(style, CharacterStyle) else str(style).strip()
    return doc.styles[name]


def _apply_para_props(
    style,
    *,
    font_name: str = "Times New Roman",
    size_pt: float = 14.0,
    lang: str = "ru-RU",
    bold: bool = False,
    italic: bool = False,
    all_caps: bool = False,
    color: str = "000000",
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.JUSTIFY,
    first_line_cm: float | None = 1.25,
    left_cm: float | None = 0.0,
    right_cm: float | None = 0.0,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
    line_spacing: float = 1.5,
    keep_next: bool = False,
    keep_lines: bool = False,
    page_break_before: bool = False,
    suppress_hyphens: bool = False,
    widow_control: bool = True,
    outline_lvl: int | None = None,
    num_id: int | str | None = None,
    ilvl: int = 0,
    tabs: list[tuple] | None = None,
    shading_fill: str | None = None,
    borders: bool = False,
    quick_style: bool = True,
    priority: int = 10,
) -> None:
    style.quick_style = quick_style
    style.priority = priority
    style.hidden = False
    style.unhide_when_used = False

    st_el = style._element
    pPr = st_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        st_el.append(pPr)
    rPr = st_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        st_el.append(rPr)

    set_fonts(rPr, font_name)
    set_sz(rPr, size_pt)
    set_color(rPr, color)
    set_lang(rPr, lang)
    set_bool_xml(rPr, "w:b", bold)
    set_bool_xml(rPr, "w:bCs", bold)
    set_bool_xml(rPr, "w:i", italic)
    set_bool_xml(rPr, "w:iCs", italic)
    set_bool_xml(rPr, "w:caps", all_caps)

    pf = style.paragraph_format
    pf.alignment = align
    if left_cm is not None:
        pf.left_indent = Cm(left_cm)
    else:
        pf.left_indent = None
    if right_cm is not None:
        pf.right_indent = Cm(right_cm)
    else:
        pf.right_indent = None
    if first_line_cm is not None:
        pf.first_line_indent = Cm(first_line_cm)
    else:
        pf.first_line_indent = None

    if first_line_cm is None and left_cm is None and right_cm is None:
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            pPr.remove(ind)
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    pf.line_spacing = line_spacing
    pf.keep_with_next = keep_next
    pf.keep_together = keep_lines
    pf.page_break_before = page_break_before
    pf.widow_control = widow_control

    set_bool_xml(pPr, "w:suppressAutoHyphens", suppress_hyphens)

    if outline_lvl is not None:
        set_outline_lvl(pPr, outline_lvl)
    if num_id == "inherit" or num_id is None:
        clear_numpr(pPr)
    else:
        set_numpr(pPr, int(num_id), ilvl)

    if tabs is not None:
        set_tabs(pPr, tabs)
    else:
        tabs_el = pPr.find(qn("w:tabs"))
        if tabs_el is not None:
            pPr.remove(tabs_el)
    if shading_fill:
        set_shading(pPr, shading_fill)
    if borders:
        set_p_borders(pPr)

    order_ppr(pPr)
    order_rpr(rPr)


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
    с нашими экспресс-стилями списков (GostListDash, GostListAlpha, GostListDigit).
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


def _configure_doc_defaults(doc, cfg: StyleConfig) -> None:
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
    set_fonts(rPr, cfg.font_body)
    set_sz(rPr, cfg.size_body_pt)
    set_color(rPr, "000000")
    set_lang(rPr, cfg.language)
    order_rpr(rPr)


def build_all_styles(
    doc,
    config: StyleConfig | None = None,
    *,
    num_id_map: dict[AbstractNumId, int] | None = None,
    only_missing_custom: bool = False,
) -> None:
    """
    Настроить стили документа согласно StyleConfig.

    При only_missing_custom=True добавляет только отсутствующие пользовательские стили
    (не трогая существующие Normal, Heading 1..9, toc и текущую галерею стилей).
    """
    cfg = config or StyleConfig()
    nid_map = num_id_map or {k: int(k) for k in AbstractNumId}

    if not only_missing_custom:
        if cfg.clean_quick_styles:
            _hide_builtin_quick_styles(doc)
        _clean_builtin_list_numpr(doc)
        _configure_doc_defaults(doc, cfg)

    base_kw: dict[str, Any] = {"font_name": cfg.font_body, "lang": cfg.language}

    # 1. Normal ("Обычный")
    normal = doc.styles[ParagraphStyle.NORMAL.value]
    if not only_missing_custom:
        _apply_para_props(
            normal,
            **base_kw,
            size_pt=cfg.size_body_pt,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            first_line_cm=cfg.first_line_cm,
            line_spacing=cfg.line_spacing,
            suppress_hyphens=False,
            quick_style=True,
            priority=1,
        )

    # 2. Встроенные Heading 1..9 (скрыты из ленты, оставлены для внутренней совместимости)
    h1_align = WD_ALIGN_PARAGRAPH.CENTER if cfg.h1_align_center else WD_ALIGN_PARAGRAPH.LEFT
    if not only_missing_custom:
        for lvl in range(1, 10):
            h = doc.styles[f"Heading {lvl}"]
            h.base_style = normal
            h.next_paragraph_style = normal
            if lvl == 1:
                _apply_para_props(
                    h,
                    **base_kw,
                    size_pt=cfg.size_body_pt,
                    bold=True,
                    all_caps=cfg.h1_all_caps,
                    align=h1_align,
                    first_line_cm=cfg.h1_first_line_cm,
                    space_before_pt=0,
                    space_after_pt=12,
                    line_spacing=cfg.line_spacing,
                    keep_next=True,
                    keep_lines=True,
                    page_break_before=True,
                    suppress_hyphens=True,
                    outline_lvl=0,
                    num_id=nid_map[AbstractNumId.HEADINGS_BUILTIN],
                    ilvl=0,
                    quick_style=False,
                    priority=60 + lvl,
                )
            else:
                _apply_para_props(
                    h,
                    **base_kw,
                    size_pt=cfg.size_body_pt,
                    bold=True,
                    all_caps=False,
                    align=WD_ALIGN_PARAGRAPH.LEFT,
                    first_line_cm=cfg.first_line_cm,
                    space_before_pt=12,
                    space_after_pt=12,
                    line_spacing=cfg.line_spacing,
                    keep_next=True,
                    keep_lines=True,
                    page_break_before=False,
                    suppress_hyphens=True,
                    outline_lvl=lvl - 1,
                    num_id=nid_map[AbstractNumId.HEADINGS_BUILTIN],
                    ilvl=lvl - 1,
                    quick_style=False,
                    priority=60 + lvl,
                )

        # 3. Системные toc 1..4 (скрыты из ленты)
        toc_specs = (
            [(0.0, 0.0), (1.25, -0.75), (2.05, -1.05), (2.85, -1.35)]
            if cfg.toc_hanging_indent
            else [(0.0, 0.0), (0.5, 0.0), (1.0, 0.0), (1.5, 0.0)]
        )
        for idx, (left_cm, first_cm) in enumerate(toc_specs, start=1):
            sname = f"toc {idx}"
            try:
                toc_s = doc.styles[sname]
            except KeyError:
                toc_s = doc.styles.add_style(sname, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
            toc_s.base_style = normal
            _apply_para_props(
                toc_s,
                **base_kw,
                size_pt=cfg.size_body_pt,
                bold=False,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                first_line_cm=first_cm,
                left_cm=left_cm,
                space_before_pt=0,
                space_after_pt=2,
                line_spacing=1.15,
                keep_lines=True,
                suppress_hyphens=True,
                tabs=[("right", cfg.body_width_dxa, "dot")],
                quick_style=False,
                priority=70 + idx,
            )

        # 4. Footnote Text (скрыт из ленты)
        try:
            fn_s = doc.styles[BuiltinParagraphStyle.FOOTNOTE_TEXT.value]
        except KeyError:
            fn_s = doc.styles.add_style(BuiltinParagraphStyle.FOOTNOTE_TEXT.value, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
        fn_s.base_style = normal
        _apply_para_props(
            fn_s,
            **base_kw,
            size_pt=cfg.size_footnote_pt,
            bold=False,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            first_line_cm=cfg.first_line_cm,
            line_spacing=1.0,
            space_before_pt=0,
            space_after_pt=0,
            quick_style=False,
            priority=80,
        )

    # ==========================================================
    # ПОЛЬЗОВАТЕЛЬСКИЕ СТИЛИ АБЗАЦЕВ (по ParagraphStyle Enum)
    # ==========================================================
    def add_pstyle(pstyle: ParagraphStyle, *, base=normal, next_style=None, **kwargs):
        try:
            s = doc.styles[pstyle.value]
            if only_missing_custom:
                if pstyle in (ParagraphStyle.LIST_DASH, ParagraphStyle.LIST_ALPHA, ParagraphStyle.LIST_DIGIT):
                    st_el = s._element
                    pPr = st_el.find(qn("w:pPr"))
                    if pPr is not None and pPr.find(qn("w:numPr")) is None and "num_id" in kwargs:
                        nid = kwargs["num_id"]
                        if nid not in ("inherit", None):
                            set_numpr(pPr, int(nid), kwargs.get("ilvl", 0))
                return s
        except KeyError:
            s = doc.styles.add_style(pstyle.value, WD_STYLE_TYPE.PARAGRAPH)
            s.style_id = pstyle.style_id
        if base is not None:
            s.base_style = base
        _apply_para_props(s, lang=cfg.language, **kwargs)
        if next_style is not None:
            s.next_paragraph_style = next_style
        return s

    add_pstyle(
        ParagraphStyle.NO_INDENT,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=0.0,
        line_spacing=cfg.line_spacing,
        suppress_hyphens=False,
        quick_style=True,
        priority=2,
    )

    add_pstyle(
        ParagraphStyle.HEADING_1,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=cfg.h1_all_caps,
        align=h1_align,
        first_line_cm=cfg.h1_first_line_cm,
        space_before_pt=0,
        space_after_pt=12,
        line_spacing=cfg.line_spacing,
        keep_next=True,
        keep_lines=True,
        page_break_before=True,
        suppress_hyphens=True,
        outline_lvl=0,
        num_id=nid_map[AbstractNumId.HEADINGS_CUSTOM],
        ilvl=0,
        quick_style=True,
        priority=3,
    )

    add_pstyle(
        ParagraphStyle.HEADING_2,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=cfg.first_line_cm,
        space_before_pt=12,
        space_after_pt=12,
        line_spacing=cfg.line_spacing,
        keep_next=True,
        keep_lines=True,
        page_break_before=False,
        suppress_hyphens=True,
        outline_lvl=1,
        num_id=nid_map[AbstractNumId.HEADINGS_CUSTOM],
        ilvl=1,
        quick_style=True,
        priority=4,
    )

    s_h3 = add_pstyle(
        ParagraphStyle.HEADING_3,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=cfg.first_line_cm,
        space_before_pt=12,
        space_after_pt=12,
        line_spacing=cfg.line_spacing,
        keep_next=True,
        keep_lines=True,
        page_break_before=False,
        suppress_hyphens=True,
        outline_lvl=2,
        num_id=nid_map[AbstractNumId.HEADINGS_CUSTOM],
        ilvl=2,
        quick_style=True,
        priority=5,
    )

    add_pstyle(
        ParagraphStyle.HEADING_4,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=cfg.first_line_cm,
        space_before_pt=12,
        space_after_pt=12,
        line_spacing=cfg.line_spacing,
        keep_next=True,
        keep_lines=True,
        page_break_before=False,
        suppress_hyphens=True,
        outline_lvl=3,
        num_id=nid_map[AbstractNumId.HEADINGS_CUSTOM],
        ilvl=3,
        quick_style=True,
        priority=6,
    )

    add_pstyle(
        ParagraphStyle.POINT,
        base=s_h3,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=False,
        all_caps=False,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=cfg.first_line_cm,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=cfg.line_spacing,
        keep_next=False,
        keep_lines=False,
        suppress_hyphens=False,
        outline_lvl=9,
        num_id="inherit",
        quick_style=True,
        priority=7,
    )

    add_pstyle(
        ParagraphStyle.HEADING_UNNUMBERED,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=12,
        line_spacing=cfg.line_spacing,
        keep_next=True,
        keep_lines=True,
        page_break_before=True,
        suppress_hyphens=True,
        outline_lvl=0,
        num_id=None,
        quick_style=True,
        priority=8,
    )

    add_pstyle(
        ParagraphStyle.HEADING_NO_TOC,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=12,
        line_spacing=cfg.line_spacing,
        keep_next=True,
        keep_lines=True,
        page_break_before=True,
        suppress_hyphens=True,
        outline_lvl=9,
        num_id=None,
        quick_style=True,
        priority=9,
    )

    # Таблицы
    s_tbl = add_pstyle(
        ParagraphStyle.TABLE_BODY,
        font_name=cfg.font_body,
        size_pt=cfg.size_table_pt,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=1.0,
        suppress_hyphens=False,
        quick_style=True,
        priority=10,
    )
    if not (only_missing_custom and s_tbl.next_paragraph_style == s_tbl):
        s_tbl.next_paragraph_style = s_tbl

    add_pstyle(
        ParagraphStyle.TABLE_HEADER,
        base=s_tbl,
        next_style=s_tbl,
        font_name=cfg.font_body,
        size_pt=cfg.size_table_pt,
        bold=cfg.table_header_bold,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=1.0,
        keep_next=True,
        suppress_hyphens=True,
        quick_style=True,
        priority=11,
    )

    add_pstyle(
        ParagraphStyle.TABLE_CAPTION,
        next_style=s_tbl,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=0.0,
        space_before_pt=12,
        space_after_pt=6,
        line_spacing=cfg.caption_line_spacing,
        keep_next=True,
        keep_lines=True,
        suppress_hyphens=True,
        quick_style=True,
        priority=12,
    )

    # Код (Листинг)
    s_code = add_pstyle(
        ParagraphStyle.CODE_BLOCK,
        font_name=cfg.font_code,
        size_pt=cfg.size_code_pt,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=0.0,
        left_cm=0.35 if cfg.code_borders or cfg.code_shading_hex else 0.0,
        right_cm=0.35 if cfg.code_borders or cfg.code_shading_hex else 0.0,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=1.0,
        keep_lines=True,
        suppress_hyphens=True,
        shading_fill=cfg.code_shading_hex,
        borders=cfg.code_borders,
        quick_style=True,
        priority=13,
    )
    if not (only_missing_custom and s_code.next_paragraph_style == s_code):
        s_code.next_paragraph_style = s_code

    # Перечисления
    s_dash = add_pstyle(
        ParagraphStyle.LIST_DASH,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=None,
        left_cm=None,
        right_cm=None,
        line_spacing=cfg.line_spacing,
        num_id=nid_map[AbstractNumId.LIST_DASH],
        ilvl=0,
        quick_style=True,
        priority=15,
    )
    if not (only_missing_custom and s_dash.next_paragraph_style == s_dash):
        s_dash.next_paragraph_style = s_dash

    s_let = add_pstyle(
        ParagraphStyle.LIST_ALPHA,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=None,
        left_cm=None,
        right_cm=None,
        line_spacing=cfg.line_spacing,
        num_id=nid_map[AbstractNumId.LIST_ALPHA],
        ilvl=0,
        quick_style=True,
        priority=16,
    )
    if not (only_missing_custom and s_let.next_paragraph_style == s_let):
        s_let.next_paragraph_style = s_let

    s_dig = add_pstyle(
        ParagraphStyle.LIST_DIGIT,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=None,
        left_cm=None,
        right_cm=None,
        line_spacing=cfg.line_spacing,
        num_id=nid_map[AbstractNumId.LIST_DIGIT],
        ilvl=0,
        quick_style=True,
        priority=17,
    )
    if not (only_missing_custom and s_dig.next_paragraph_style == s_dig):
        s_dig.next_paragraph_style = s_dig

    # Рисунки
    s_fig_cap = add_pstyle(
        ParagraphStyle.FIGURE_CAPTION,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=12,
        line_spacing=cfg.caption_line_spacing,
        keep_lines=True,
        suppress_hyphens=True,
        quick_style=True,
        priority=20,
    )
    add_pstyle(
        ParagraphStyle.FIGURE,
        next_style=s_fig_cap,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=12,
        space_after_pt=6,
        line_spacing=1.0,
        keep_next=True,
        quick_style=True,
        priority=19,
    )

    # Формулы и экспликация
    add_pstyle(
        ParagraphStyle.FORMULA,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_cm=0.0,
        space_before_pt=cfg.formula_space_before_pt,
        space_after_pt=cfg.formula_space_after_pt,
        line_spacing=cfg.line_spacing,
        suppress_hyphens=True,
        tabs=[("center", cfg.center_tab_dxa), ("right", cfg.body_width_dxa)],
        quick_style=True,
        priority=21,
    )

    is_vkr = cfg.preset is StandardPreset.VKR_DIK_2018
    add_pstyle(
        ParagraphStyle.EXPLICATION,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        left_cm=None if is_vkr else cfg.explication_left_cm,
        right_cm=None if is_vkr else 0.0,
        first_line_cm=None if is_vkr else cfg.explication_first_line_cm,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=cfg.line_spacing,
        tabs=None if is_vkr else cfg.explication_tabs_dxa,
        quick_style=True,
        priority=22,
    )

    # Примечание и Пример
    add_pstyle(
        ParagraphStyle.NOTE,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_note_pt,
        bold=False,
        italic=False,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=cfg.first_line_cm,
        space_before_pt=6,
        space_after_pt=6,
        line_spacing=cfg.line_spacing,
        quick_style=True,
        priority=23,
    )

    add_pstyle(
        ParagraphStyle.EXAMPLE,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_example_pt,
        bold=cfg.example_bold,
        italic=cfg.example_italic,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=cfg.first_line_cm,
        space_before_pt=3,
        space_after_pt=3,
        line_spacing=cfg.line_spacing,
        quick_style=True,
        priority=24,
    )

    # Список источников
    s_bib = add_pstyle(
        ParagraphStyle.BIBLIOGRAPHY,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_cm=cfg.first_line_cm,
        left_cm=0.0,
        line_spacing=cfg.line_spacing,
        num_id=nid_map[AbstractNumId.BIBLIOGRAPHY],
        ilvl=0,
        quick_style=True,
        priority=25,
    )
    if not (only_missing_custom and s_bib.next_paragraph_style == s_bib):
        s_bib.next_paragraph_style = s_bib

    # Приложения
    add_pstyle(
        ParagraphStyle.APPENDIX,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=cfg.appendix_title_all_caps,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=12,
        line_spacing=1.2,
        keep_next=True,
        keep_lines=True,
        page_break_before=True,
        suppress_hyphens=True,
        outline_lvl=0,
        quick_style=True,
        priority=26,
    )

    add_pstyle(
        ParagraphStyle.APPENDIX_NUM,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=1.2,
        keep_next=True,
        page_break_before=True,
        suppress_hyphens=True,
        quick_style=True,
        priority=27,
    )
    add_pstyle(
        ParagraphStyle.APPENDIX_STATUS,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=False,
        italic=True,
        all_caps=False,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=6,
        line_spacing=1.2,
        keep_next=True,
        suppress_hyphens=True,
        quick_style=True,
        priority=28,
    )
    add_pstyle(
        ParagraphStyle.APPENDIX_TITLE,
        next_style=normal,
        font_name=cfg.font_body,
        size_pt=cfg.size_body_pt,
        bold=True,
        all_caps=cfg.appendix_title_all_caps,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=12,
        line_spacing=1.2,
        keep_next=True,
        suppress_hyphens=True,
        quick_style=True,
        priority=29,
    )

    # Колонтитул
    add_pstyle(
        ParagraphStyle.HEADER,
        font_name=cfg.font_body,
        size_pt=cfg.size_header_pt,
        bold=False,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0.0,
        space_before_pt=0,
        space_after_pt=0,
        line_spacing=1.0,
        suppress_hyphens=True,
        quick_style=True,
        priority=30,
    )

    # Заголовки уровней 5–9
    extra_headings = [
        ParagraphStyle.HEADING_5,
        ParagraphStyle.HEADING_6,
        ParagraphStyle.HEADING_7,
        ParagraphStyle.HEADING_8,
        ParagraphStyle.HEADING_9,
    ]
    for offset, pstyle in enumerate(extra_headings):
        lvl = 5 + offset
        add_pstyle(
            pstyle,
            next_style=normal,
            font_name=cfg.font_body,
            size_pt=cfg.size_body_pt,
            bold=True,
            all_caps=False,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=cfg.first_line_cm,
            space_before_pt=12,
            space_after_pt=12,
            line_spacing=cfg.line_spacing,
            keep_next=True,
            keep_lines=True,
            page_break_before=False,
            suppress_hyphens=True,
            outline_lvl=lvl - 1,
            num_id=nid_map[AbstractNumId.HEADINGS_CUSTOM],
            ilvl=lvl - 1,
            quick_style=True,
            priority=33 + offset,
        )

    # ==========================================================
    # СИМВОЛЬНЫЕ СТИЛИ (CharacterStyle Enum)
    # ==========================================================
    def add_cstyle(
        cstyle: CharacterStyle,
        *,
        font_name: str | None = None,
        size_pt: float | None = None,
        bold: bool | None = None,
        italic: bool | None = None,
        spacing_twips: int | None = None,
        priority: int = 14,
    ):
        try:
            cs = doc.styles[cstyle.value]
            if only_missing_custom:
                return cs
        except KeyError:
            cs = doc.styles.add_style(cstyle.value, WD_STYLE_TYPE.CHARACTER)
            cs.style_id = cstyle.style_id
        cs.quick_style = True
        cs.priority = priority
        rPr = cs._element.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            cs._element.append(rPr)
        if font_name:
            set_fonts(rPr, font_name)
        if size_pt:
            set_sz(rPr, size_pt)
        set_color(rPr, "000000")
        set_bool_xml(rPr, "w:b", bold)
        set_bool_xml(rPr, "w:i", italic)
        if spacing_twips is not None:
            sp = rPr.find(qn("w:spacing"))
            if sp is None:
                sp = OxmlElement("w:spacing")
                rPr.append(sp)
            sp.set(qn("w:val"), str(spacing_twips))
        order_rpr(rPr)
        return cs

    add_cstyle(
        CharacterStyle.INLINE_CODE,
        font_name=cfg.font_code,
        size_pt=cfg.size_inline_code_pt,
        priority=14,
    )
    add_cstyle(CharacterStyle.LETTER_SPACED, spacing_twips=30, priority=31)
    add_cstyle(CharacterStyle.TERM_BOLD, bold=True, priority=32)
