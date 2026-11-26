"""Внутренний helper распаковки GostDocument / docx.Document для единообразного API."""

from __future__ import annotations

from ..config import DocConfig, get_preset
from ..enums import StandardPreset
from ..setup.numbering import NumberingManager
from .footnotes import FootnoteManager


def default_config() -> DocConfig:
    """Конфигурация по умолчанию для «голого» docx.Document без сохранённого конфига (пресет ГОСТ 7.32-2017)."""
    return get_preset(StandardPreset.GOST_732_2017)


def remember_config(raw_doc, cfg: DocConfig) -> None:
    """Дополнительно сохранить конфиг на части документа: ``paragraph.part.document`` каждый раз новый объект-обёртка,
    а часть (``raw_doc.part``) у всех обёрток общая."""
    part = getattr(raw_doc, "part", None)
    if part is not None:
        try:
            part._gostwriter_config = cfg
        except AttributeError:  # pragma: no cover - часть без __dict__
            pass


def doc_config(raw_doc) -> DocConfig:
    """Конфиг, сохранённый в docx.Document (без побочных эффектов); если его нет — пресет ГОСТ 7.32-2017 (не сохраняется)."""
    cfg = getattr(raw_doc, "_gostwriter_config", None)
    if cfg is None:
        cfg = getattr(getattr(raw_doc, "part", None), "_gostwriter_config", None)
    return cfg if cfg is not None else default_config()


def unwrap_doc(doc):
    """Вернуть (raw_docx, DocConfig, NumberingManager, FootnoteManager) для GostDocument или docx.Document."""
    if hasattr(doc, "raw_doc") and hasattr(doc, "config") and hasattr(doc, "numbering"):
        return doc.raw_doc, doc.config, doc.numbering, doc.footnotes

    cfg = getattr(doc, "_gostwriter_config", None)
    if cfg is None:
        cfg = getattr(getattr(doc, "part", None), "_gostwriter_config", None)
    if cfg is None:
        cfg = default_config()
    doc._gostwriter_config = cfg
    remember_config(doc, cfg)

    numbering = getattr(doc, "_gostwriter_numbering", None)
    if numbering is None:
        numbering = NumberingManager(doc, cfg)
        doc._gostwriter_numbering = numbering

    footnotes = getattr(doc, "_gostwriter_footnotes", None)
    if footnotes is None:
        footnotes = FootnoteManager(doc, cfg.elements.footnote, styles=cfg.styles)
        doc._gostwriter_footnotes = footnotes

    return doc, cfg, numbering, footnotes
