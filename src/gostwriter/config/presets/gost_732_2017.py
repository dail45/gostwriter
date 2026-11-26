"""Пресет ГОСТ 7.32-2017 (отчёт о НИР): чем он отличается от общего костяка ``_common``."""

from __future__ import annotations

from ..basics import Basics
from ..doc_config import DocConfig
from ..page import Margins
from . import _common as common

PRESET = {
    "name": "gost_732_2017",
    "title": "ГОСТ 7.32-2017 (отчёт о НИР)",
    "description": (
        "Базовый стандарт для отчётов о НИР и технических отчётов: поля 20/20/30/15 мм "
        "(10 мм с amendment_right_10mm=True), номер страницы внизу по центру без шифра, "
        "заголовки строчными с абзацного отступа 1,25 см, без разрядки и рамок листинга."
    ),
    "when_to_use": (
        "По умолчанию для любых отчётов о НИР, технических отчётов, пояснительных записок и документов, "
        "если не запрошен другой конкретный стандарт или вуз."
    ),
    "aliases": ["gost", "gost_732", "7.32_2017", "nir"],
    "base": None,
    "options": {
        "amendment_right_10mm": "bool — правое поле 10 мм вместо 15 мм (поправка ИУС № 12-2018)",
    },
}


def gost_732_2017(basics: Basics | None = None, *, amendment_right_10mm: bool = False) -> DocConfig:
    """Собрать ``DocConfig`` по ГОСТ 7.32-2017; ``amendment_right_10mm`` — правое поле 10 мм вместо 15 мм."""
    cfg = common.base_config(
        "gost_732_2017", basics, {"amendment_right_10mm": True} if amendment_right_10mm else {}
    )
    b = cfg.basics
    st = cfg.styles

    # страница и колонтитулы: номер внизу по центру, шифра нет
    cfg.page.margins = Margins(
        top_mm=20.0, bottom_mm=20.0, left_mm=30.0, right_mm=10.0 if amendment_right_10mm else 15.0, gutter_mm=0.0
    )
    cfg.header_footer.page_number.where = "bottom"
    cfg.header_footer.doc_code = None

    # заголовок 1: строчные, слева, абзацный отступ; таблицы: шапка не полужирная; подписи 1,0
    common.set_h1(cfg, all_caps=False, center=False, first_line_cm=b.first_line_cm)
    st.update("table_header", run={"bold": False})
    st.update("table_caption", para={"line_spacing": 1.0})
    st.update("figure_caption", para={"line_spacing": 1.0})

    # примечания и примеры — основным кеглем; пример прямым начертанием
    st.update("note", run={"size_pt": b.size_body_pt})
    st.update("example", run={"size_pt": b.size_body_pt, "bold": False, "italic": False})

    # формулы: интервалы 14 пт; экспликация — стиль с табуляциями
    st.update("formula", para={"space_before_pt": 14.0, "space_after_pt": 14.0})
    common.set_explication_tabs(cfg, start_cm=1.25, left_cm=4.5, tab_symbol_cm=2.3, tab_dash_cm=3.8)

    # листинг без заливки и рамки; оглавление с висячими отступами; приложения без прописных
    common.set_code_frame(cfg, shading=None, borders=False)
    common.set_toc_indents(cfg, hanging=True)
    common.set_appendix_caps(cfg, False)

    # elements: без разрядки меток, подпись над таблицей не выравнивается по ширине таблицы, сноска без скобки
    el = cfg.elements
    el.table.caption.label_char_style = None
    el.table.caption_align_to_table = False
    el.table.continuation_italic = False
    el.note.label_char_style = None
    el.footnote.closing_paren = False

    common.finalize(cfg)
    return cfg


build = gost_732_2017
