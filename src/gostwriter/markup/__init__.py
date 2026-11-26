"""GWML — разметка текста документа поверх ``GostDocument.add_*`` (спецификация: docs/design/markup_v1_plan.md)."""

from __future__ import annotations

from .api import parse, write
from .errors import MarkupError

__all__ = ["MarkupError", "parse", "write"]
