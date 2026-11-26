"""Пресет ВКР по учебному пособию Д.И. Дика (2018): чем он отличается от общего костяка ``_common``."""

from __future__ import annotations

from ..basics import Basics
from ..doc_config import DocConfig
from ..page import DocCodeSpec, Margins
from . import _common as common

DOC_CODE = "41287462.ДП26.101201109 81"

PRESET = {
    "name": "vkr",
    "title": "ВКР по методике Д.И. Дика (2018)",
    "description": (
        "Выпускная квалификационная работа по учебному пособию Д.И. Дика (2018): поля 25/15/25/10 мм, "
        "номер страницы вверху с шифром документа, Заголовок 1 ПРОПИСНЫМИ по центру, разрядка «Т а б л и ц а» / "
        "«П р и м е ч а н и е», полужирная шапка таблиц, листинги в рамке с заливкой #F7F7F7, сноски со скобкой )."
    ),
    "when_to_use": (
        "Когда пользователь явно просит ВКР, дипломное проектирование или оформление по методичке Д.И. Дика (2018) "
        "и при этом не выбран более специфичный пользовательский пресет вуза."
    ),
    "aliases": ["vkr_dik", "vkr_dik_2018", "dik"],
    "base": None,
    "options": {},
}


def vkr_dik_2018(basics: Basics | None = None) -> DocConfig:
    """Собрать ``DocConfig`` для ВКР (Дик, 2018)."""
    cfg = common.base_config("vkr", basics, {})
    b = cfg.basics
    st = cfg.styles

    # страница и колонтитулы: номер вверху, под ним шифр
    cfg.page.margins = Margins(top_mm=25.0, bottom_mm=15.0, left_mm=25.0, right_mm=10.0, gutter_mm=0.0)
    cfg.header_footer.page_number.where = "top"
    cfg.header_footer.doc_code = DocCodeSpec(
        text=DOC_CODE, style="header", placement="below_number", font=b.font_body, size_pt=b.size_body_pt
    )

    # заголовок 1: ПРОПИСНЫМИ по центру без отступа; шапка таблицы полужирная; подписи с межстрочным как у текста
    common.set_h1(cfg, all_caps=True, center=True, first_line_cm=0.0)
    st.update("table_header", run={"bold": True})
    st.update("table_caption", para={"line_spacing": b.line_spacing})
    st.update("figure_caption", para={"line_spacing": b.line_spacing})

    # примечания и примеры — малым кеглем; пример полужирным курсивом
    st.update("note", run={"size_pt": b.size_small_pt})
    st.update("example", run={"size_pt": b.size_small_pt, "bold": True, "italic": True})

    # формулы: интервалы 6 пт; экспликация — динамические табуляции (методичка Дика)
    st.update("formula", para={"space_before_pt": 6.0, "space_after_pt": 6.0})
    common.set_explication_dik(cfg, start_cm=0.0, left_cm=2.8, tab_symbol_cm=1.3, tab_dash_cm=2.1)

    # листинг с заливкой и рамкой; оглавление лесенкой; приложения прописными
    common.set_code_frame(cfg, shading="F7F7F7", borders=True)
    common.set_toc_indents(cfg, hanging=False)
    common.set_appendix_caps(cfg, True)

    # elements: разрядка меток «Таблица»/«Примечание», подпись над таблицей по ширине таблицы, сноска со скобкой
    el = cfg.elements
    el.table.caption.label_char_style = "letter_spaced"
    el.table.caption_align_to_table = True
    el.table.continuation_italic = True
    el.note.label_char_style = "letter_spaced"
    el.footnote.closing_paren = True

    common.finalize(cfg)
    return cfg


build = vkr_dik_2018
