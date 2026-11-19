"""Экспорт документов в формат .docx."""

from __future__ import annotations

from pathlib import Path

from ..authoring._context import unwrap_doc


def save_docx(doc, out_path: str | Path) -> Path:
    """Финализировать XML-части (сноски и др.) и сохранить документ в формате .docx."""
    raw_doc, _cfg, _nh, fn = unwrap_doc(doc)
    fn.finalize_blob()

    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    raw_doc.save(str(target))
    return target
