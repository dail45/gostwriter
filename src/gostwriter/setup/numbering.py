"""Настройка многоуровневой нумерации заголовков и списков в word/numbering.xml."""

from __future__ import annotations

from enum import IntEnum

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ..config import StyleConfig, cm_to_dxa, list_level_indent_dxa
from ..enums import BuiltinParagraphStyle, ParagraphStyle
from .xml_utils import set_fonts


class AbstractNumId(IntEnum):
    """Логические идентификаторы схем нумерации библиотеки в word/numbering.xml."""

    HEADINGS_CUSTOM = 1
    HEADINGS_BUILTIN = 2
    LIST_DASH = 3
    LIST_ALPHA = 4
    LIST_DIGIT = 5
    BIBLIOGRAPHY = 7
    LIST_DECIMAL_PAREN = 5


def _make_lvl(
    ilvl: int,
    num_fmt: str,
    lvl_text: str,
    *,
    suff: str = "space",
    left: int = 0,
    first_line: int = 709,
    start: int = 1,
    font_name: str = "Times New Roman",
    p_style: str | None = None,
    lvl_jc: str = "left",
) -> OxmlElement:
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), str(ilvl))

    s_el = OxmlElement("w:start")
    s_el.set(qn("w:val"), str(start))
    lvl.append(s_el)

    nf = OxmlElement("w:numFmt")
    nf.set(qn("w:val"), num_fmt)
    lvl.append(nf)

    if p_style:
        ps = OxmlElement("w:pStyle")
        ps.set(qn("w:val"), p_style)
        lvl.append(ps)

    sf = OxmlElement("w:suff")
    sf.set(qn("w:val"), suff)
    lvl.append(sf)

    lt = OxmlElement("w:lvlText")
    lt.set(qn("w:val"), lvl_text)
    lvl.append(lt)

    lj = OxmlElement("w:lvlJc")
    lj.set(qn("w:val"), lvl_jc)
    lvl.append(lj)

    pPr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(left))
    ind.set(qn("w:firstLine"), str(first_line))
    pPr.append(ind)
    lvl.append(pPr)

    rPr = OxmlElement("w:rPr")
    set_fonts(rPr, font_name)
    lvl.append(rPr)
    return lvl


def _build_abstract_num_el(abs_id: int, multi_level_type: str, levels: list[OxmlElement]) -> OxmlElement:
    abs_el = OxmlElement("w:abstractNum")
    abs_el.set(qn("w:abstractNumId"), str(abs_id))
    mlt = OxmlElement("w:multiLevelType")
    mlt.set(qn("w:val"), multi_level_type)
    abs_el.append(mlt)
    for lvl in levels:
        abs_el.append(lvl)
    return abs_el


def _insert_abstract_num(numbering, abs_el: OxmlElement) -> None:
    """Вставить <w:abstractNum> строго до первого <w:num> по схеме ECMA-376."""
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abs_el)
    else:
        numbering.append(abs_el)


def _replace_abstract_levels(abs_el: OxmlElement, multi_level_type: str, levels: list[OxmlElement]) -> None:
    """Обновить уровни внутри существующего <w:abstractNum>, сохранив его abstractNumId."""
    for child in list(abs_el):
        abs_el.remove(child)
    mlt = OxmlElement("w:multiLevelType")
    mlt.set(qn("w:val"), multi_level_type)
    abs_el.append(mlt)
    for lvl in levels:
        abs_el.append(lvl)


def _desired_schemes(doc, cfg: StyleConfig):
    def _sid(name: str, fallback: str) -> str:
        try:
            return doc.styles[name].style_id
        except KeyError:
            return fallback

    first_line_dxa = cfg.first_line_dxa
    h1_first_line_dxa = cm_to_dxa(cfg.h1_first_line_cm)
    h1_jc = "center" if cfg.h1_align_center else "left"

    custom_headings = [
        ParagraphStyle.HEADING_1,
        ParagraphStyle.HEADING_2,
        ParagraphStyle.HEADING_3,
        ParagraphStyle.HEADING_4,
        ParagraphStyle.HEADING_5,
        ParagraphStyle.HEADING_6,
        ParagraphStyle.HEADING_7,
        ParagraphStyle.HEADING_8,
        ParagraphStyle.HEADING_9,
    ]
    builtin_headings = [
        BuiltinParagraphStyle.HEADING_1,
        BuiltinParagraphStyle.HEADING_2,
        BuiltinParagraphStyle.HEADING_3,
        BuiltinParagraphStyle.HEADING_4,
        BuiltinParagraphStyle.HEADING_5,
        BuiltinParagraphStyle.HEADING_6,
        BuiltinParagraphStyle.HEADING_7,
        BuiltinParagraphStyle.HEADING_8,
        BuiltinParagraphStyle.HEADING_9,
    ]

    return [
        (
            AbstractNumId.HEADINGS_CUSTOM,
            (_sid(ParagraphStyle.HEADING_1.value, ParagraphStyle.HEADING_1.style_id), "VkrH1"),
            "multilevel",
            [
                _make_lvl(
                    lv,
                    "decimal",
                    ".".join(f"%{k + 1}" for k in range(lv + 1)),
                    left=0,
                    first_line=h1_first_line_dxa if lv == 0 else first_line_dxa,
                    font_name=cfg.font_body,
                    p_style=_sid(h_style.value, h_style.style_id),
                    lvl_jc=h1_jc if lv == 0 else "left",
                )
                for lv, h_style in enumerate(custom_headings)
            ],
        ),
        (
            AbstractNumId.HEADINGS_BUILTIN,
            (_sid(BuiltinParagraphStyle.HEADING_1.value, "Heading1"),),
            "multilevel",
            [
                _make_lvl(
                    lv,
                    "decimal",
                    ".".join(f"%{k + 1}" for k in range(lv + 1)),
                    left=0,
                    first_line=h1_first_line_dxa if lv == 0 else first_line_dxa,
                    font_name=cfg.font_body,
                    p_style=_sid(h_style.value, f"Heading{lv + 1}"),
                    lvl_jc=h1_jc if lv == 0 else "left",
                )
                for lv, h_style in enumerate(builtin_headings)
            ],
        ),
        (
            AbstractNumId.LIST_DASH,
            (_sid(ParagraphStyle.LIST_DASH.value, ParagraphStyle.LIST_DASH.style_id), "VkrListDash"),
            "multilevel",
            [
                _make_lvl(
                    lv,
                    "bullet",
                    cfg.dash_char,
                    suff="space",
                    left=list_level_indent_dxa(cfg, lv)[0],
                    first_line=list_level_indent_dxa(cfg, lv)[1],
                    font_name=cfg.font_body,
                    p_style=None,
                )
                for lv in range(3)
            ],
        ),
        (
            AbstractNumId.LIST_ALPHA,
            (_sid(ParagraphStyle.LIST_ALPHA.value, ParagraphStyle.LIST_ALPHA.style_id), "VkrListAlpha"),
            "multilevel",
            [
                _make_lvl(
                    lv,
                    "russianLower",
                    f"%{lv + 1})",
                    suff="space",
                    left=list_level_indent_dxa(cfg, lv)[0],
                    first_line=list_level_indent_dxa(cfg, lv)[1],
                    font_name=cfg.font_body,
                    p_style=None,
                )
                for lv in range(3)
            ],
        ),
        (
            AbstractNumId.LIST_DIGIT,
            (_sid(ParagraphStyle.LIST_DIGIT.value, ParagraphStyle.LIST_DIGIT.style_id),),
            "multilevel",
            [
                _make_lvl(
                    lv,
                    "decimal",
                    f"%{lv + 1})",
                    suff="space",
                    left=list_level_indent_dxa(cfg, lv)[0],
                    first_line=list_level_indent_dxa(cfg, lv)[1],
                    font_name=cfg.font_body,
                    p_style=None,
                )
                for lv in range(3)
            ],
        ),
        (
            AbstractNumId.BIBLIOGRAPHY,
            (_sid(ParagraphStyle.BIBLIOGRAPHY.value, ParagraphStyle.BIBLIOGRAPHY.style_id), "VkrBib"),
            "singleLevel",
            [
                _make_lvl(
                    0,
                    "decimal",
                    "%1.",
                    suff="space",
                    left=0,
                    first_line=first_line_dxa,
                    font_name=cfg.font_body,
                    p_style=_sid(ParagraphStyle.BIBLIOGRAPHY.value, ParagraphStyle.BIBLIOGRAPHY.style_id),
                )
            ],
        ),
    ]


def setup_numbering(
    doc,
    config: StyleConfig | None = None,
    *,
    preserve_existing: bool = False,
    update_existing_ours: bool = True,
):
    """
    Настроить определения нумерации в word/numbering.xml.

    При preserve_existing=True сохраняет все существующие списки и схемы нумерации
    документа, лишь добавляя недостающие схемы (или обновляя наши собственные при
    update_existing_ours=True).
    """
    cfg = config or StyleConfig()
    numbering_part = doc.part.numbering_part
    numbering = numbering_part.numbering_definitions._numbering
    schemes = _desired_schemes(doc, cfg)

    if not preserve_existing:
        for child in list(numbering):
            numbering.remove(child)

        abs_id_map: dict[AbstractNumId, int] = {}
        num_id_map: dict[AbstractNumId, int] = {}
        for kind, _match_pstyles, mlt, levels in schemes:
            aid = int(kind)
            _insert_abstract_num(numbering, _build_abstract_num_el(aid, mlt, levels))
            num = OxmlElement("w:num")
            num.set(qn("w:numId"), str(aid))
            ab = OxmlElement("w:abstractNumId")
            ab.set(qn("w:val"), str(aid))
            num.append(ab)
            numbering.append(num)
            abs_id_map[kind] = aid
            num_id_map[kind] = aid
        return numbering, abs_id_map, num_id_map

    # Неразрушающий режим: анализируем существующие abstractNum и num
    existing_abs_by_id: dict[int, OxmlElement] = {}
    existing_abs_by_pstyle: dict[str, int] = {}
    for abs_el in numbering.findall(qn("w:abstractNum")):
        raw_aid = abs_el.get(qn("w:abstractNumId"))
        if raw_aid is None:
            continue
        aid = int(raw_aid)
        existing_abs_by_id[aid] = abs_el
        for ps in abs_el.findall(f".//{qn('w:pStyle')}"):
            pval = ps.get(qn("w:val"))
            if pval and pval not in existing_abs_by_pstyle:
                existing_abs_by_pstyle[pval] = aid

    existing_nums_by_abs: dict[int, int] = {}
    used_num_ids: set[int] = set()
    for num_el in numbering.findall(qn("w:num")):
        raw_nid = num_el.get(qn("w:numId"))
        if raw_nid is None:
            continue
        nid = int(raw_nid)
        used_num_ids.add(nid)
        # Не считаем переопределения с lvlOverride как базовый статический экземпляр
        if num_el.find(qn("w:lvlOverride")) is not None:
            continue
        ab_el = num_el.find(qn("w:abstractNumId"))
        if ab_el is not None and ab_el.get(qn("w:val")) is not None:
            ab_val = int(ab_el.get(qn("w:val")))
            existing_nums_by_abs.setdefault(ab_val, nid)

    # Карта привязки стилей к abstractNumId через numPr в styles.xml (для стилей без pStyle в abstractNum)
    existing_styles_num_map: dict[str, int] = {}
    if hasattr(doc, "styles") and hasattr(doc.styles, "_element"):
        for st in doc.styles._element.findall(f".//{qn('w:style')}"):
            sid = st.get(qn("w:styleId"))
            pPr = st.find(qn("w:pPr"))
            if pPr is not None:
                numPr = pPr.find(qn("w:numPr"))
                if numPr is not None:
                    numId_el = numPr.find(qn("w:numId"))
                    if numId_el is not None:
                        raw_n = numId_el.get(qn("w:val"))
                        if raw_n:
                            nid_val = int(raw_n)
                            for num_el in numbering.findall(qn("w:num")):
                                if num_el.get(qn("w:numId")) == str(nid_val):
                                    ab_el = num_el.find(qn("w:abstractNumId"))
                                    if ab_el is not None and ab_el.get(qn("w:val")):
                                        existing_styles_num_map[sid] = int(ab_el.get(qn("w:val")))
                                        break

    next_abs_id = max(existing_abs_by_id.keys(), default=0) + 1
    next_num_id = max(used_num_ids, default=0) + 1

    abs_id_map = {}
    num_id_map = {}

    for kind, match_pstyles, mlt, levels in schemes:
        matched_aid = None
        for ps_id in match_pstyles:
            if ps_id in existing_abs_by_pstyle:
                matched_aid = existing_abs_by_pstyle[ps_id]
                break
            if ps_id in existing_styles_num_map:
                matched_aid = existing_styles_num_map[ps_id]
                break

        if matched_aid is None and int(kind) in existing_abs_by_id:
            cand_abs = existing_abs_by_id[int(kind)]
            cand_fmt = [nf.get(qn("w:val")) for nf in cand_abs.findall(f".//{qn('w:numFmt')}")]
            scheme_fmt = [
                lvl.find(qn("w:numFmt")).get(qn("w:val"))
                for lvl in levels
                if lvl.find(qn("w:numFmt")) is not None
            ]
            if cand_fmt and scheme_fmt and cand_fmt[0] == scheme_fmt[0]:
                matched_aid = int(kind)

        if matched_aid is not None:
            if update_existing_ours:
                _replace_abstract_levels(existing_abs_by_id[matched_aid], mlt, levels)
            aid = matched_aid
        else:
            aid = next_abs_id
            next_abs_id += 1
            _insert_abstract_num(numbering, _build_abstract_num_el(aid, mlt, levels))

        if aid in existing_nums_by_abs:
            nid = existing_nums_by_abs[aid]
        else:
            nid = next_num_id
            next_num_id += 1
            num = OxmlElement("w:num")
            num.set(qn("w:numId"), str(nid))
            ab = OxmlElement("w:abstractNumId")
            ab.set(qn("w:val"), str(aid))
            num.append(ab)
            numbering.append(num)
            existing_nums_by_abs[aid] = nid

        abs_id_map[kind] = aid
        num_id_map[kind] = nid

    return numbering, abs_id_map, num_id_map


class NumberingManager:
    """Менеджер экземпляров нумерации с гарантированным сбросом счётчика для каждого нового списка."""

    def __init__(
        self,
        doc,
        config: StyleConfig | None = None,
        *,
        preserve_existing: bool = False,
        update_existing_ours: bool = True,
    ) -> None:
        self.numbering, self.abstract_id_map, self.num_id_map = setup_numbering(
            doc,
            config,
            preserve_existing=preserve_existing,
            update_existing_ours=update_existing_ours,
        )
        used_nids = [
            int(el.get(qn("w:numId")))
            for el in self.numbering.findall(qn("w:num"))
            if el.get(qn("w:numId")) is not None
        ]
        self.next_num_id = max(used_nids, default=0) + 1

    def new_restarted_num(self, abstract_id: AbstractNumId | int, ilvl: int = 0, start: int = 1) -> int:
        """Создать новый w:num со сбросом счётчика startOverride и вернуть его numId."""
        if isinstance(abstract_id, AbstractNumId):
            resolved_abs_id = self.abstract_id_map.get(abstract_id, int(abstract_id))
        else:
            resolved_abs_id = int(abstract_id)

        nid = self.next_num_id
        self.next_num_id += 1
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(nid))
        ab = OxmlElement("w:abstractNumId")
        ab.set(qn("w:val"), str(resolved_abs_id))
        num.append(ab)
        ovr = OxmlElement("w:lvlOverride")
        ovr.set(qn("w:ilvl"), str(ilvl))
        so = OxmlElement("w:startOverride")
        so.set(qn("w:val"), str(start))
        ovr.append(so)
        num.append(ovr)
        self.numbering.append(num)
        return nid


NumberingHelper = NumberingManager
