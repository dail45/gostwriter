"""Позиционное редактирование, поиск, замена и перевод существующих документов в пресеты ГОСТ/ВКР."""

from __future__ import annotations

import copy
import re
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator, Sequence

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from ..config import DocConfig
from ..enums import StandardPreset
from ..setup import setup_document
from ..setup.styles import resolve_paragraph_style
from ..setup.xml_utils import order_ppr
from ._context import doc_config, remember_config, unwrap_doc
from ._util import apply_cell_valign, apply_table_borders, apply_table_margins, to_wd_align
from .lists import add_list
from .text import TextContent, add_rich_runs, add_text


def _heading_name_map(cfg: DocConfig) -> dict[str, int]:
    """Имена стилей заголовков -> уровень: шаблоны ``conversion.heading_name_templates`` и имена стилей уровней."""
    mapping: dict[str, int] = {}
    heads = cfg.elements.headings
    templates = cfg.elements.conversion.heading_name_templates
    for n in range(1, heads.max_level + 1):
        for tmpl in templates:
            mapping[tmpl.format(n=n)] = n
    for n, key in enumerate(heads.levels, start=1):
        sdef = cfg.styles.paragraph.get(key)
        if sdef is not None:
            mapping[sdef.name] = n
    return mapping


def _unnumbered_names(cfg: DocConfig) -> set[str]:
    """Имена стилей структурных заголовков (без номера / вне оглавления)."""
    heads = cfg.elements.headings
    return {cfg.styles.paragraph[k].name for k in (heads.unnumbered, heads.no_toc) if k in cfg.styles.paragraph}


def _style_name(style, cfg: DocConfig | None) -> str:
    """Имя стиля Word по ключу / Enum (если конфиг его знает) либо сама строка."""
    if cfg is not None:
        try:
            sdef = cfg.styles[style]
        except KeyError:
            sdef = None
        name = getattr(sdef, "name", None)
        if name:
            return name
    return str(getattr(style, "value", style))


def _iter_all_paragraphs(raw_doc, *, include_tables: bool = True, include_headers_footers: bool = False) -> Iterator[Paragraph]:
    yield from raw_doc.paragraphs
    if include_tables:
        for tbl in raw_doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    yield from cell.paragraphs
    if include_headers_footers:
        for sec in raw_doc.sections:
            for hf in (
                sec.header,
                sec.footer,
                sec.first_page_header,
                sec.first_page_footer,
                sec.even_page_header,
                sec.even_page_footer,
            ):
                yield from hf.paragraphs


def _style_matches(para: Paragraph, style, cfg: DocConfig | None = None) -> bool:
    """Совпадает ли стиль абзаца со стилем (ключ / Enum / имя); «Обычный» сравнивается по ``normal_style_names``."""
    target = _style_name(style, cfg)
    sname = para.style.name if para.style is not None else ""
    if cfg is not None:
        normal_names = set(cfg.elements.conversion.normal_style_names)
        normal_names.add(_style_name(cfg.elements.body_style, cfg))
        if target in normal_names:
            return sname in normal_names
    return sname == target


def find_paragraphs(
    doc,
    query: str | None = None,
    *,
    regex: bool = False,
    style=None,
    exact: bool = False,
    in_tables: bool = False,
) -> list[Paragraph]:
    """Найти все абзацы в документе по тексту/регулярному выражению и/или стилю (ключ, Enum или имя)."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    pattern = re.compile(query) if (query is not None and regex) else None
    results: list[Paragraph] = []

    for p in _iter_all_paragraphs(raw_doc, include_tables=in_tables, include_headers_footers=False):
        if style is not None and not _style_matches(p, style, cfg):
            continue
        if query is not None:
            txt = p.text
            if pattern is not None:
                if not pattern.search(txt):
                    continue
            elif exact:
                if txt.strip() != query.strip():
                    continue
            else:
                if query not in txt:
                    continue
        results.append(p)
    return results


def find_paragraph(
    doc,
    query: str | None = None,
    *,
    regex: bool = False,
    style=None,
    exact: bool = False,
    in_tables: bool = False,
    index: int = 0,
    required: bool = True,
) -> Paragraph | None:
    """Найти один абзац по критериям и индексу (или выбросить LookupError, если required=True)."""
    matches = find_paragraphs(doc, query, regex=regex, style=style, exact=exact, in_tables=in_tables)
    if index < len(matches):
        return matches[index]
    if required:
        raise LookupError(f"Абзац по запросу query={query!r}, style={style!r}, index={index} не найден.")
    return None


def _detect_heading_level(para: Paragraph, cfg: DocConfig) -> int | None:
    sname = para.style.name if para.style is not None else ""
    heading_names = _heading_name_map(cfg)
    if sname in heading_names:
        return heading_names[sname]
    if sname in _unnumbered_names(cfg):
        return 1
    pPr = para._p.find(qn("w:pPr"))
    if pPr is not None:
        ol = pPr.find(qn("w:outlineLvl"))
        if ol is not None and ol.get(qn("w:val")) is not None:
            val = int(ol.get(qn("w:val")))
            if 0 <= val < cfg.elements.headings.max_level:
                return val + 1
    return None


def find_heading(
    doc,
    title_query: str,
    *,
    level: int | None = None,
    exact: bool = False,
    regex: bool = False,
    required: bool = True,
) -> Paragraph | None:
    """Найти абзац-заголовок раздела, подраздела или структурного элемента."""
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    pattern = re.compile(title_query) if regex else None
    for p in raw_doc.paragraphs:
        lvl = _detect_heading_level(p, cfg)
        if lvl is None:
            continue
        if level is not None and lvl != level:
            continue
        txt = p.text
        if pattern is not None:
            if not pattern.search(txt):
                continue
        elif exact:
            if txt.strip() != title_query.strip():
                continue
        elif title_query not in txt:
            continue
        return p
    if required:
        raise LookupError(f"Заголовок {title_query!r} (level={level}) не найден в документе.")
    return None


def find_tables(
    doc,
    *,
    caption_query: str | None = None,
    header_contains: str | None = None,
) -> list[Table]:
    """Найти таблицы в документе по тексту подписи над таблицей и/или содержимому шапки."""
    raw_doc, _cfg, _nh, _fn = unwrap_doc(doc)
    body = raw_doc._body._body
    children = list(body)
    tbl_map = {t._tbl: t for t in raw_doc.tables}

    results: list[Table] = []
    for idx, el in enumerate(children):
        if el not in tbl_map:
            continue
        tbl = tbl_map[el]
        if caption_query is not None:
            prev_texts = []
            for back in (1, 2):
                if idx - back >= 0 and children[idx - back].tag == qn("w:p"):
                    prev_texts.append("".join(children[idx - back].itertext()))
            if not any(caption_query in t for t in prev_texts):
                continue
        if header_contains is not None:
            hdr_text = " ".join(c.text for c in tbl.rows[0].cells) if tbl.rows else ""
            if header_contains not in hdr_text:
                continue
        results.append(tbl)
    return results


def find_table(
    doc,
    *,
    caption_query: str | None = None,
    header_contains: str | None = None,
    index: int = 0,
    required: bool = True,
) -> Table | None:
    """Найти одну таблицу по подписи/шапке и индексу."""
    matches = find_tables(doc, caption_query=caption_query, header_contains=header_contains)
    if index < len(matches):
        return matches[index]
    if required:
        raise LookupError(f"Таблица (caption_query={caption_query!r}, header_contains={header_contains!r}) не найдена.")
    return None


def _resolve_anchor_element(doc, anchor):
    if isinstance(anchor, Paragraph):
        return anchor._p
    if isinstance(anchor, Table):
        return anchor._tbl
    if isinstance(anchor, str):
        p = find_paragraph(doc, anchor, required=True)
        return p._p
    if hasattr(anchor, "tag"):
        return anchor
    raise TypeError(f"Неподдерживаемый тип якоря: {type(anchor).__name__}")


@contextmanager
def _insert_relative(doc, anchor, *, position: str, replace_anchor: bool = False):
    raw_doc, _cfg, _nh, _fn = unwrap_doc(doc)
    anchor_el = _resolve_anchor_element(doc, anchor)
    body = raw_doc._body._body
    before_els = list(body)
    before_set = set(before_els)

    yield doc

    created = [
        ch
        for ch in list(body)
        if ch not in before_set and ch.tag != qn("w:sectPr")
    ]
    if not created:
        return

    if position == "before":
        for el in created:
            anchor_el.addprevious(el)
    elif position == "after":
        cursor = anchor_el
        for el in created:
            cursor.addnext(el)
            cursor = el
    else:
        raise ValueError(f"Неизвестная позиция вставки: {position!r}")

    if replace_anchor and anchor_el.getparent() is not None:
        anchor_el.getparent().remove(anchor_el)


def insert_before(doc, anchor, *, replace_anchor: bool = False):
    """
    Контекстный менеджер позиционной вставки ПЕРЕД указанным якорем
    (Paragraph, Table, XML-элемент или строка поиска абзаца).
    """
    return _insert_relative(doc, anchor, position="before", replace_anchor=replace_anchor)


def insert_after(doc, anchor, *, replace_anchor: bool = False):
    """
    Контекстный менеджер позиционной вставки ПОСЛЕ указанного якоря
    (Paragraph, Table, XML-элемент или строка поиска абзаца).
    """
    return _insert_relative(doc, anchor, position="after", replace_anchor=replace_anchor)


def insert_at_section_end(doc, heading_query: str, *, level: int | None = None):
    """
    Контекстный менеджер вставки в конец указанного раздела/подраздела
    (непосредственно перед следующим заголовком того же или более высокого уровня).
    """
    raw_doc, cfg, _nh, _fn = unwrap_doc(doc)
    heading_p = find_heading(doc, heading_query, level=level, required=True)
    target_lvl = _detect_heading_level(heading_p, cfg) or 1

    body = raw_doc._body._body
    children = list(body)
    p_map = {p._p: p for p in raw_doc.paragraphs}

    start_idx = children.index(heading_p._p)
    last_section_el = heading_p._p
    for el in children[start_idx + 1 :]:
        if el.tag == qn("w:sectPr"):
            break
        if el in p_map:
            next_lvl = _detect_heading_level(p_map[el], cfg)
            if next_lvl is not None and next_lvl <= target_lvl:
                break
        last_section_el = el

    return insert_after(doc, last_section_el)


def insert_text_before(doc, anchor, content: TextContent, *, style=None, **kwargs):
    """Вставить один абзац текста со стилем (None — ``cfg.elements.body_style``) строго перед якорем."""
    created = []
    with insert_before(doc, anchor):
        created.append(add_text(doc, content, style=style, **kwargs))
    return created[0]


def insert_text_after(doc, anchor, content: TextContent, *, style=None, **kwargs):
    """Вставить один абзац текста со стилем (None — ``cfg.elements.body_style``) строго после якоря."""
    created = []
    with insert_after(doc, anchor):
        created.append(add_text(doc, content, style=style, **kwargs))
    return created[0]


def insert_list_before(doc, anchor, items: Sequence[TextContent], **kwargs) -> list:
    """Вставить список строго перед якорем."""
    created = []
    with insert_before(doc, anchor):
        created.extend(add_list(doc, items, **kwargs))
    return created


def insert_list_after(doc, anchor, items: Sequence[TextContent], **kwargs) -> list:
    """Вставить список строго после якоря."""
    created = []
    with insert_after(doc, anchor):
        created.extend(add_list(doc, items, **kwargs))
    return created


def _is_plain_text_run(r_el) -> bool:
    for forbidden in ("w:fldChar", "w:instrText", "w:drawing", "w:footnoteReference", "w:endnoteReference", "w:br"):
        if r_el.find(qn(forbidden)) is not None:
            return False
    return r_el.find(qn("w:t")) is not None


def _replace_in_paragraph(paragraph: Paragraph, pattern: re.Pattern[str], replacement: str, limit: int = 0) -> int:
    """Заменить текст по регулярному выражению/строке в пределах абзаца с сохранением стилей runs."""
    segs: list[list[Any]] = []  # [t_el, start, end, text]
    offset = 0
    for child in paragraph._p:
        if child.tag != qn("w:r") or not _is_plain_text_run(child):
            continue
        t_els = child.findall(qn("w:t"))
        if not t_els:
            continue
        if len(t_els) > 1:
            combined = "".join(t.text or "" for t in t_els)
            t_els[0].text = combined
            for extra_t in t_els[1:]:
                child.remove(extra_t)
        t_el = t_els[0]
        txt = t_el.text or ""
        if not txt:
            continue
        segs.append([t_el, offset, offset + len(txt), txt])
        offset += len(txt)

    if not segs:
        return 0

    full_text = "".join(s[3] for s in segs)
    matches = list(pattern.finditer(full_text))
    if not matches:
        return 0
    if limit > 0:
        matches = matches[:limit]

    for m in reversed(matches):
        m_start, m_end = m.start(), m.end()
        repl_str = m.expand(replacement) if pattern.groups else replacement
        hit_indices = [i for i, (_t, s0, s1, _txt) in enumerate(segs) if s1 > m_start and s0 < m_end]
        if not hit_indices:
            continue

        first_i = hit_indices[0]
        last_i = hit_indices[-1]
        if first_i == last_i:
            t_el, s0, _s1, cur = segs[first_i]
            l0 = m_start - s0
            l1 = m_end - s0
            new_txt = cur[:l0] + repl_str + cur[l1:]
            t_el.text = new_txt
            t_el.set(qn("xml:space"), "preserve")
            segs[first_i][3] = new_txt
        else:
            t_first, f_s0, _f_s1, f_cur = segs[first_i]
            new_first = f_cur[: m_start - f_s0] + repl_str
            t_first.text = new_first
            t_first.set(qn("xml:space"), "preserve")
            segs[first_i][3] = new_first

            for mid_i in hit_indices[1:-1]:
                t_mid = segs[mid_i][0]
                t_mid.text = ""
                segs[mid_i][3] = ""

            t_last, l_s0, _l_s1, l_cur = segs[last_i]
            new_last = l_cur[m_end - l_s0 :]
            t_last.text = new_last
            t_last.set(qn("xml:space"), "preserve")
            segs[last_i][3] = new_last

    return len(matches)


def replace_text(
    doc,
    old: str,
    new: str,
    *,
    regex: bool = False,
    count: int = 0,
    include_tables: bool = True,
    include_headers_footers: bool = True,
) -> int:
    """
    Заменить текст во всём документе (включая сплитнутые runs, таблицы и колонтитулы),
    сохраняя форматирование, картинки, сноски и формулы. Возвращает число выполненных замен.
    """
    raw_doc, _cfg, _nh, _fn = unwrap_doc(doc)
    pattern = re.compile(old if regex else re.escape(old))
    total = 0
    for p in _iter_all_paragraphs(
        raw_doc,
        include_tables=include_tables,
        include_headers_footers=include_headers_footers,
    ):
        remaining = max(0, count - total) if count > 0 else 0
        total += _replace_in_paragraph(p, pattern, new, limit=remaining)
        if count > 0 and total >= count:
            break
    return total


def fill_placeholders(
    doc,
    mapping: dict[str, Any],
    *,
    delimiters: tuple[str, str] = ("{{", "}}"),
    include_tables: bool = True,
    include_headers_footers: bool = True,
) -> int:
    """Заменить словарь шаблонных переменных (например {{NAME}} -> 'Иванов') по всему документу."""
    left_d, right_d = delimiters
    total = 0
    for key, val in mapping.items():
        token = f"{left_d}{key}{right_d}"
        total += replace_text(
            doc,
            token,
            str(val),
            regex=False,
            include_tables=include_tables,
            include_headers_footers=include_headers_footers,
        )
    return total


def update_paragraph(
    paragraph: Paragraph,
    content: TextContent,
    *,
    style=None,
) -> Paragraph:
    """Обновить содержимое и (опционально) стиль существующего абзаца без потери его позиции."""
    raw_doc = paragraph.part.document
    if style is not None:
        paragraph.style = resolve_paragraph_style(raw_doc, style, doc_config(raw_doc))
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)
    if content:
        add_rich_runs(paragraph, content)
    return paragraph


def remove_block(target) -> None:
    """Безопасно удалить абзац, таблицу или список объектов из документа."""
    if isinstance(target, (list, tuple)):
        for item in target:
            remove_block(item)
        return
    if isinstance(target, Paragraph):
        el = target._p
    elif isinstance(target, Table):
        el = target._tbl
    elif hasattr(target, "getparent"):
        el = target
    else:
        raise TypeError(f"Неподдерживаемый тип объекта для удаления: {type(target).__name__}")
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def set_table_cell(
    table: Table,
    row_idx: int,
    col_idx: int,
    content: TextContent,
    *,
    style=None,
    align=None,
) -> Paragraph:
    """Обновить текст и форматирование ячейки существующей таблицы."""
    cell = table.cell(row_idx, col_idx)
    for extra in list(cell.paragraphs[1:]):
        extra._element.getparent().remove(extra._element)
    p = cell.paragraphs[0]
    if style is not None:
        p.style = resolve_paragraph_style(p.part.document, style, doc_config(p.part.document))
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)
    if content:
        add_rich_runs(p, content)
    if align is not None:
        p.alignment = to_wd_align(align)
    return p


def _clone_table_row_after(table: Table, ref_row_idx: int, insert_at_idx: int | None = None):
    ref_tr = table.rows[ref_row_idx]._tr
    new_tr = copy.deepcopy(ref_tr)
    if insert_at_idx is None or insert_at_idx >= len(table.rows):
        table._tbl.append(new_tr)
    else:
        table.rows[insert_at_idx]._tr.addprevious(new_tr)
    # Очистить trHeader у клонированной строки данных, если копировали с шапки
    trPr = new_tr.find(qn("w:trPr"))
    if trPr is not None:
        th = trPr.find(qn("w:tblHeader"))
        if th is not None:
            trPr.remove(th)
    return new_tr


def append_table_row(
    table: Table,
    row_values: Sequence[TextContent],
    *,
    col_aligns: Sequence | None = None,
    style=None,
) -> int:
    """Добавить строку в конец существующей таблицы (стиль None — ``cfg.elements.table.body_style``)."""
    if style is None:
        style = doc_config(table.part.document).elements.table.body_style
    ref_idx = max(0, len(table.rows) - 1)
    _clone_table_row_after(table, ref_idx)
    new_idx = len(table.rows) - 1
    for ci, val in enumerate(row_values):
        al = col_aligns[ci] if col_aligns and ci < len(col_aligns) else None
        set_table_cell(table, new_idx, ci, val, style=style, align=al)
    return new_idx


def insert_table_row(
    table: Table,
    row_idx: int,
    row_values: Sequence[TextContent],
    *,
    col_aligns: Sequence | None = None,
    style=None,
) -> int:
    """Вставить новую строку в указанную позицию таблицы (стиль None — ``cfg.elements.table.body_style``)."""
    if style is None:
        style = doc_config(table.part.document).elements.table.body_style
    ref_idx = min(max(0, row_idx), len(table.rows) - 1)
    _clone_table_row_after(table, ref_idx, insert_at_idx=row_idx)
    for ci, val in enumerate(row_values):
        al = col_aligns[ci] if col_aligns and ci < len(col_aligns) else None
        set_table_cell(table, row_idx, ci, val, style=style, align=al)
    return row_idx


def delete_table_row(table: Table, row_idx: int) -> None:
    """Удалить строку таблицы по индексу."""
    tr = table.rows[row_idx]._tr
    parent = tr.getparent()
    if parent is not None:
        parent.remove(tr)


@dataclass
class ConversionReport:
    """Статистика перевода существующего документа в целевой пресет."""

    preset: str   # имя пресета/конфига (``cfg.name``)
    sections_updated: int = 0
    paragraphs_restyled: int = 0
    headings_converted: int = 0
    direct_formatting_cleared: int = 0
    tables_updated: int = 0
    footnotes_updated: int = 0


def _clear_direct_para_formatting(para: Paragraph, *, is_heading: bool) -> bool:
    changed = False
    pPr = para._p.find(qn("w:pPr"))
    if pPr is not None:
        drop_tags = ["w:jc", "w:spacing", "w:ind", "w:shd", "w:tabs"]
        if is_heading:
            drop_tags.extend(["w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:suppressAutoHyphens", "w:numPr"])
        for tag in drop_tags:
            el = pPr.find(qn(tag))
            if el is not None:
                pPr.remove(el)
                changed = True
        order_ppr(pPr)

    for r in para._p.findall(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            continue
        # Не трогаем фрагменты с символьным стилем вроде Код (в тексте)
        if rPr.find(qn("w:rStyle")) is not None:
            continue
        r_drop = ["w:rFonts", "w:sz", "w:szCs", "w:color"]
        if is_heading:
            r_drop.extend(["w:b", "w:bCs", "w:caps", "w:u"])
        for tag in r_drop:
            el = rPr.find(qn(tag))
            if el is not None:
                rPr.remove(el)
                changed = True
    return changed


def _borders_el_has_visible(tb) -> bool | None:
    if tb is None:
        return None
    for side in tb:
        val = side.get(qn("w:val"))
        if val not in ("nil", "none", None):
            return True
    return False


def _has_visible_table_borders(tbl: Table) -> bool:
    tblPr = tbl._tbl.tblPr
    direct = _borders_el_has_visible(tblPr.find(qn("w:tblBorders")))
    if direct is not None:
        return direct

    try:
        st = tbl.style
    except Exception:
        st = None
    if st is not None:
        st_tblPr = st._element.find(qn("w:tblPr"))
        if st_tblPr is not None:
            from_style = _borders_el_has_visible(st_tblPr.find(qn("w:tblBorders")))
            if from_style is not None:
                return from_style

    for tr in tbl._tbl.findall(qn("w:tr"))[:5]:
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is not None and _borders_el_has_visible(tcPr.find(qn("w:tcBorders"))):
                return True
    return False


def convert_to_preset(
    doc,
    config: DocConfig | StandardPreset | str | Path = StandardPreset.GOST_732_2017,
    *,
    convert_builtin_styles: bool = True,
    clear_direct_formatting: bool = True,
    restyle_tables: bool = False,
    update_headers: bool = True,
) -> ConversionReport:
    """
    Перевести существующий открытый документ в целевую конфигурацию (``DocConfig``, имя / ``StandardPreset``
    пресета либо путь к TOML v2: ``Path`` / строка на ``.toml``) без уничтожения его содержимого, таблиц, рисунков, сносок и пользовательских списков.
    Правила распознавания стилей и заголовков — ``cfg.elements.conversion``.
    """
    from .document import _resolve_config

    raw_doc, _old_cfg, _old_nh, fn = unwrap_doc(doc)
    new_cfg = _resolve_config(config)
    conv = new_cfg.elements.conversion
    heads = new_cfg.elements.headings

    ctx = setup_document(
        raw_doc,
        new_cfg,
        preserve_existing=True,
        apply_styles=True,
        apply_page_setup=True,
        apply_headers_footers=update_headers,
    )

    remember_config(raw_doc, new_cfg)
    if hasattr(doc, "config"):
        doc.config = new_cfg
    if hasattr(doc, "numbering"):
        doc.numbering = ctx.numbering

    fn_updated = fn.sync_format(new_cfg.elements.footnote, styles=new_cfg.styles)

    report = ConversionReport(
        preset=new_cfg.name,
        sections_updated=len(raw_doc.sections),
        footnotes_updated=fn_updated,
    )

    heading_names = _heading_name_map(new_cfg)
    unnumbered_names = _unnumbered_names(new_cfg)
    no_toc_titles = frozenset(conv.no_toc_h1_titles)
    unnumbered_titles = frozenset(conv.unnumbered_h1_titles)
    body_names = frozenset(conv.body_style_names)
    list_map = dict(conv.list_style_map)
    keep_names = {_style_name(k, new_cfg) for k in conv.keep_style_keys}
    clear_keys = (conv.body_target_style, *conv.keep_style_keys)

    for para in raw_doc.paragraphs:
        sname = para.style.name if para.style is not None else ""
        is_heading = False

        if convert_builtin_styles:
            if sname in heading_names or sname in unnumbered_names:
                is_heading = True
                clean_title = para.text.strip().rstrip(conv.title_strip_chars).upper()
                if clean_title in no_toc_titles:
                    para.style = resolve_paragraph_style(raw_doc, heads.no_toc, new_cfg)
                    report.headings_converted += 1
                elif clean_title in unnumbered_titles:
                    para.style = resolve_paragraph_style(raw_doc, heads.unnumbered, new_cfg)
                    report.headings_converted += 1
                elif sname in heading_names:
                    lvl = heading_names[sname]
                    para.style = resolve_paragraph_style(raw_doc, heads.levels[lvl - 1], new_cfg)
                    report.headings_converted += 1
            elif sname in body_names:
                para.style = resolve_paragraph_style(raw_doc, conv.body_target_style, new_cfg)
                report.paragraphs_restyled += 1
            elif sname in list_map:
                para.style = resolve_paragraph_style(raw_doc, list_map[sname], new_cfg)
                report.paragraphs_restyled += 1
            elif sname in keep_names:
                report.paragraphs_restyled += 1
        else:
            is_heading = _detect_heading_level(para, new_cfg) is not None

        if clear_direct_formatting and (
            is_heading or any(_style_matches(para, key, new_cfg) for key in clear_keys)
        ):
            if _clear_direct_para_formatting(para, is_heading=is_heading):
                report.direct_formatting_cleared += 1

    if restyle_tables:
        fmt = new_cfg.styles.table[conv.restyle_tables_format]
        hdr_style = resolve_paragraph_style(raw_doc, conv.restyle_header_style, new_cfg)
        body_style = resolve_paragraph_style(raw_doc, conv.restyle_body_style, new_cfg)
        for tbl in raw_doc.tables:
            if not _has_visible_table_borders(tbl):
                continue
            apply_table_borders(tbl, fmt)
            apply_table_margins(tbl, fmt)
            for ri, row in enumerate(tbl.rows):
                target_st = hdr_style if ri == 0 else body_style
                trPr = row._tr.get_or_add_trPr()
                if ri == 0 and fmt.repeat_header and trPr.find(qn("w:tblHeader")) is None:
                    trPr.append(OxmlElement("w:tblHeader"))
                for cell in row.cells:
                    apply_cell_valign(cell, fmt)
                    for cp in cell.paragraphs:
                        cp.style = target_st
            report.tables_updated += 1

    return report
