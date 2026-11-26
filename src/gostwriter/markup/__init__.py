"""GWML — разметка текста документа поверх ``GostDocument.add_*`` (спецификация: docs/design/markup_v1_plan.md)."""

from __future__ import annotations

from .api import check, parse, render, write
from .errors import MarkupError

__all__ = ["MarkupError", "check", "parse", "render", "write"]
