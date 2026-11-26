"""Публичные точки входа разметки: ``parse`` (без документа) и ``write`` (разметка -> документ)."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any

from .ast import Node
from .blocks import parse_blocks
from .errors import DEFAULT_SOURCE, MarkupError
from .numbering import assign, get_state
from .render import render_nodes
from .source import prepare


def caller_source(depth: int = 1) -> str:
    """Метка источника ``"file.py:LINE (markup)"`` по кадру вызывающего (``depth`` кадров выше вызова этой функции).

    Best effort: номер строки — строка вызова ``write()``; при любой неудаче — ``"<markup>"``.
    """
    try:
        frame = sys._getframe(depth + 1)
        return f"{os.path.basename(frame.f_code.co_filename)}:{frame.f_lineno} (markup)"
    except (ValueError, AttributeError):  # pragma: no cover - нет кадра / нестандартный интерпретатор
        return DEFAULT_SOURCE


def _stamp(err: MarkupError, source: str) -> None:
    if err.source == DEFAULT_SOURCE:
        err.source = source


def parse(markup: str, *, source: str = DEFAULT_SOURCE) -> list[Node]:
    """Разобрать разметку в AST. Не требует ни документа, ни конфигурации (для тестов и линтера)."""
    try:
        prepared = prepare(markup, source=source)
        return parse_blocks(prepared.text, prepared.first_line)
    except MarkupError as err:
        _stamp(err, source)
        raise


def _write(
    doc: Any,
    markup: Any,
    *,
    base_dir: str | Path | None,
    objects: dict[str, Any],
    source: str,
) -> None:
    """Общая реализация ``write``: ``source`` уже вычислен вызывающим (кадр его вызывающего кода)."""
    try:
        prepared = prepare(markup, objects, source=source)
        nodes = parse_blocks(prepared.text, prepared.first_line, interps=prepared.interps)
        # Нумерация считается на копии и фиксируется на документе после успешной проверки (дубли id, висячие
        # ссылки). Если упадёт уже сам рендер, документ остаётся частично заполненным, а счётчики — продвинутыми.
        state = get_state(doc).copy()
        assign(nodes, state, doc.config.elements.markup)
        doc._markup_state = state
        render_nodes(
            doc,
            nodes,
            base_dir=base_dir if base_dir is not None else os.getcwd(),
            objects=prepared.objects,
            state=state,
        )
    except MarkupError as err:
        _stamp(err, source)
        raise


def write(doc: Any, markup: Any, /, *, base_dir: str | Path | None = None, **objects: Any) -> None:
    """Разметка GWML -> вызовы ``doc.add_*``. ``objects`` доступны в атрибутах как ``@name``.

    Ошибки получают метку ``file.py:LINE (markup)`` по месту вызова. Состояние нумерации (фаза 3) хранится на документе.
    """
    _write(doc, markup, base_dir=base_dir, objects=objects, source=caller_source(1))
