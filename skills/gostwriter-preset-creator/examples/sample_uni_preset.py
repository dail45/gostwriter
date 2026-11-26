"""Пример пользовательского пресета для GostWriter: СТО организации / вуза поверх ГОСТ 7.32-2017."""

from __future__ import annotations

from gostwriter import Basics, DocCodeSpec, DocConfig, presets

PRESET = {
    "name": "sample_uni",
    "title": "Пример пресета вуза (СТО ВУЗ)",
    "description": (
        "Отчёты и пояснительные записки на базе ГОСТ 7.32-2017: левое поле 25 мм, правое 10 мм, "
        "заголовки 1-го уровня по центру прописными, полужирная шапка таблиц, оглавление «ОГЛАВЛЕНИЕ»."
    ),
    "when_to_use": "Образец пользовательского пресета; выбирать при запросе примера пресета sample_uni.",
    "aliases": ["sample_sto"],
    "base": "gost_732_2017",
    "options": {
        "doc_code": "str | None — необязательный шифр документа в верхнем колонтитуле",
    },
}


def build(basics: Basics | None = None, *, doc_code: str | None = None) -> DocConfig:
    """Собрать DocConfig для пресета 'sample_uni'."""
    cfg = presets.gost_732_2017(basics, amendment_right_10mm=True)
    b = cfg.basics

    cfg.page.margins.left_mm = 25.0
    cfg.styles.update(
        "heading_1",
        run={"all_caps": True, "size_pt": b.size_body_pt},
        para={"align": "center", "first_line_cm": 0.0},
    )
    cfg.styles.update("table_header", run={"bold": True})
    cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"

    if doc_code:
        cfg.header_footer.page_number.where = "top"
        cfg.header_footer.doc_code = DocCodeSpec(
            text=doc_code,
            style="header",
            placement="below_number",
            font=b.font_body,
            size_pt=b.size_body_pt,
        )

    cfg.validate()
    return cfg
