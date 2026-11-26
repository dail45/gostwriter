"""Настройка многоуровневой нумерации заголовков и списков в word/numbering.xml."""

from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ..config import DocConfig, NumberingLevel
from .xml_utils import set_fonts


def _make_lvl(ilvl: int, level: NumberingLevel, p_style: str | None) -> OxmlElement:
    """Собрать ``w:lvl`` из ``NumberingLevel``; ``p_style`` — готовый styleId привязки уровня."""
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), str(ilvl))

    s_el = OxmlElement("w:start")
    s_el.set(qn("w:val"), str(level.start))
    lvl.append(s_el)

    nf = OxmlElement("w:numFmt")
    nf.set(qn("w:val"), level.fmt)
    lvl.append(nf)

    if p_style:
        ps = OxmlElement("w:pStyle")
        ps.set(qn("w:val"), p_style)
        lvl.append(ps)

    sf = OxmlElement("w:suff")
    sf.set(qn("w:val"), level.suffix)
    lvl.append(sf)

    lt = OxmlElement("w:lvlText")
    lt.set(qn("w:val"), level.text)
    lvl.append(lt)

    lj = OxmlElement("w:lvlJc")
    lj.set(qn("w:val"), level.align)
    lvl.append(lj)

    pPr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(level.left_dxa))
    ind.set(qn("w:firstLine"), str(level.first_line_dxa))
    pPr.append(ind)
    lvl.append(pPr)

    if level.font is not None:
        rPr = OxmlElement("w:rPr")
        set_fonts(rPr, level.font)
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


def _desired_schemes(doc, cfg: DocConfig):
    """Схемы нумерации из ``cfg.numbering``: (ключ, ``w:abstractNumId``, styleId для сопоставления, тип, уровни)."""

    def _sid(style_key: str) -> str:
        """styleId стиля в документе по его имени; если стиля нет — styleId из конфигурации."""
        sdef = cfg.styles.paragraph[style_key]
        try:
            return doc.styles[sdef.name].style_id
        except KeyError:
            return sdef.style_id

    schemes = []
    for key, ndef in cfg.numbering.items():
        match = [_sid(sk) for sk in ndef.match_styles] + list(ndef.match_style_ids)
        levels = [
            _make_lvl(lv, level, _sid(level.style) if level.style else None)
            for lv, level in enumerate(ndef.levels)
        ]
        schemes.append((key, ndef.abstract_id, tuple(match), "multilevel" if ndef.multilevel else "singleLevel", levels))
    return schemes


def setup_numbering(
    doc,
    cfg: DocConfig,
    *,
    preserve_existing: bool = False,
    update_existing_ours: bool = True,
):
    """
    Настроить определения нумерации в word/numbering.xml.

    При preserve_existing=True сохраняет все существующие списки и схемы нумерации
    документа, лишь добавляя недостающие схемы (или обновляя наши собственные при
    update_existing_ours=True).

    Возвращает ``(numbering, abs_id_map, num_id_map)``; карты ключуются ключом схемы ``cfg.numbering``.
    """
    numbering_part = doc.part.numbering_part
    numbering = numbering_part.numbering_definitions._numbering
    schemes = _desired_schemes(doc, cfg)

    if not preserve_existing:
        for child in list(numbering):
            numbering.remove(child)

        abs_id_map: dict[str, int] = {}
        num_id_map: dict[str, int] = {}
        for kind, aid, _match_pstyles, mlt, levels in schemes:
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

    for kind, logical_id, match_pstyles, mlt, levels in schemes:
        matched_aid = None
        for ps_id in match_pstyles:
            if ps_id in existing_abs_by_pstyle:
                matched_aid = existing_abs_by_pstyle[ps_id]
                break
            if ps_id in existing_styles_num_map:
                matched_aid = existing_styles_num_map[ps_id]
                break

        if matched_aid is None and logical_id in existing_abs_by_id:
            cand_abs = existing_abs_by_id[logical_id]
            cand_fmt = [nf.get(qn("w:val")) for nf in cand_abs.findall(f".//{qn('w:numFmt')}")]
            scheme_fmt = [
                lvl.find(qn("w:numFmt")).get(qn("w:val"))
                for lvl in levels
                if lvl.find(qn("w:numFmt")) is not None
            ]
            if cand_fmt and scheme_fmt and cand_fmt[0] == scheme_fmt[0]:
                matched_aid = logical_id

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
        cfg: DocConfig,
        *,
        preserve_existing: bool = False,
        update_existing_ours: bool = True,
    ) -> None:
        self.numbering, self.abstract_id_map, self.num_id_map = setup_numbering(
            doc,
            cfg,
            preserve_existing=preserve_existing,
            update_existing_ours=update_existing_ours,
        )
        used_nids = [
            int(el.get(qn("w:numId")))
            for el in self.numbering.findall(qn("w:num"))
            if el.get(qn("w:numId")) is not None
        ]
        self.next_num_id = max(used_nids, default=0) + 1

    def new_restarted_num(self, numbering_key: str, *, ilvl: int = 0, start: int = 1) -> int:
        """Создать новый w:num со сбросом счётчика startOverride для схемы ``numbering_key`` и вернуть его numId."""
        resolved_abs_id = self.abstract_id_map[numbering_key]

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
