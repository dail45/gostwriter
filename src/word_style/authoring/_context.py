"""Внутренний helper распаковки GostDocument / docx.Document для единообразного API."""

from __future__ import annotations

from ..config import StyleConfig
from ..setup.numbering import NumberingManager
from .footnotes import FootnoteManager


def unwrap_doc(doc):
    """Вернуть (raw_docx, StyleConfig, NumberingManager, FootnoteManager) для GostDocument или docx.Document."""
    if hasattr(doc, "raw_doc") and hasattr(doc, "config") and hasattr(doc, "numbering"):
        return doc.raw_doc, doc.config, doc.numbering, doc.footnotes

    cfg = getattr(doc, "_word_style_config", None)
    if cfg is None:
        cfg = StyleConfig()
        doc._word_style_config = cfg

    numbering = getattr(doc, "_word_style_numbering", None)
    if numbering is None:
        numbering = NumberingManager(doc, cfg)
        doc._word_style_numbering = numbering

    footnotes = getattr(doc, "_word_style_footnotes", None)
    if footnotes is None:
        footnotes = FootnoteManager(
            doc,
            closing_paren=cfg.footnote_closing_paren,
            size_pt=cfg.size_footnote_pt,
            font_name=cfg.font_body,
        )
        doc._word_style_footnotes = footnotes

    return doc, cfg, numbering, footnotes
