"""Слой настройки документа (страница, настройки Word, нумерация, стили, колонтитулы)."""

from __future__ import annotations

from dataclasses import dataclass

from ..config import DocConfig
from .headers_footers import add_field, setup_headers_footers
from .numbering import NumberingHelper, NumberingManager, setup_numbering
from .page import configure_page_setup, configure_settings
from .styles import build_all_styles, resolve_character_style, resolve_paragraph_style


@dataclass
class DocumentContext:
    """Контекст настроенного документа Word."""

    doc: object
    config: DocConfig
    numbering: NumberingManager


def setup_document(
    doc,
    cfg: DocConfig,
    *,
    preserve_existing: bool = False,
    apply_styles: bool = True,
    apply_page_setup: bool = True,
    apply_headers_footers: bool = True,
) -> DocumentContext:
    """
    Применить настройку страницы, стилей, нумерации и колонтитулов к docx.Document.

    При preserve_existing=True сохраняет существующие схемы нумерации и не удаляет
    чужие списки; при apply_styles=False дописывает только отсутствующие стили.

    Всё записывается из ``cfg.finalized()`` (встроенные Heading N и нумерация заголовков следуют за heading_N);
    в ``doc._gostwriter_config`` сохраняется исходный объект ``cfg``.
    """
    final = cfg.finalized()
    if apply_page_setup:
        configure_page_setup(doc, final)
        configure_settings(doc, final)

    numbering = NumberingManager(
        doc,
        final,
        preserve_existing=preserve_existing,
        update_existing_ours=apply_styles,
    )
    build_all_styles(
        doc,
        final,
        num_id_map=numbering.num_id_map,
        only_missing_custom=not apply_styles,
    )

    if apply_headers_footers:
        setup_headers_footers(doc, final)

    doc._gostwriter_config = cfg
    doc._gostwriter_numbering = numbering
    return DocumentContext(doc=doc, config=cfg, numbering=numbering)


__all__ = [
    "DocumentContext",
    "NumberingHelper",
    "NumberingManager",
    "add_field",
    "build_all_styles",
    "configure_page_setup",
    "configure_settings",
    "resolve_character_style",
    "resolve_paragraph_style",
    "setup_document",
    "setup_headers_footers",
    "setup_numbering",
]
