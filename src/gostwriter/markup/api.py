"""Публичные точки входа разметки: ``parse``, ``write``, ``render`` и ``check``."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any

from .ast import Heading, Node, Table
from .blocks import parse_blocks
from .errors import DEFAULT_SOURCE, MarkupError
from .frontmatter import split_frontmatter
from .numbering import MarkupState, assign, get_state
from .render import render_nodes
from .source import Prepared, prepare
from .tables import resolve_widths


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


def parse(markup: str, *, source: str = DEFAULT_SOURCE, base_dir: str | Path | None = None) -> list[Node]:
    """Разобрать разметку в AST. Не требует ни документа, ни конфигурации (для тестов и линтера)."""
    try:
        prepared = prepare(markup, source=source)
        return parse_blocks(prepared.text, prepared.first_line, base_dir=base_dir)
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
    eff_base = base_dir if base_dir is not None else os.getcwd()
    try:
        prepared = prepare(markup, objects, source=source)
        nodes = parse_blocks(
            prepared.text,
            prepared.first_line,
            interps=prepared.interps,
            base_dir=eff_base,
        )
        # Нумерация считается на копии и фиксируется на документе после успешной проверки (дубли id, висячие
        # ссылки). Если упадёт уже сам рендер, документ остаётся частично заполненным, а счётчики — продвинутыми.
        state = get_state(doc).copy()
        assign(nodes, state, doc.config.elements.markup)
        setattr(doc, "_markup_state", state)
        render_nodes(
            doc,
            nodes,
            base_dir=eff_base,
            objects=prepared.objects,
            state=state,
        )
    except MarkupError as err:
        _stamp(err, source)
        raise


def write(doc: Any, markup: Any, /, *, base_dir: str | Path | None = None, **objects: Any) -> None:
    """Разметка GWML -> вызовы ``doc.add_*``. ``objects`` доступны в атрибутах как ``@name``.

    Ошибки получают метку ``file.py:LINE (markup)`` по месту вызова. Состояние нумерации хранится на документе.
    """
    _write(doc, markup, base_dir=base_dir, objects=objects, source=caller_source(1))


def _load_gw(
    src: str | Path,
    *,
    config: Any = None,
    objects: dict[str, Any] | None = None,
) -> tuple[Any, list[Node], Prepared, Path]:
    from ..authoring.document import _resolve_config
    from ..config import ConfigError

    src_path = Path(src)
    label = str(src_path)
    try:
        raw = src_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise MarkupError(f"не удалось прочитать файл разметки «{src}»: {exc}", source=label) from None

    fm_cfg, body, first_line = split_frontmatter(raw, source=label)
    if fm_cfg is not None and config is not None:
        raise MarkupError(
            "конфигурация задана и во фронтматтере +++, и параметром config= (выберите один источник)",
            line=1,
            col=1,
            source=label,
        )
    if fm_cfg is not None:
        cfg = fm_cfg
    else:
        try:
            cfg = _resolve_config(config)
        except ConfigError as exc:
            raise MarkupError(f"ошибка конфигурации: {exc}", source=label) from None

    try:
        prepared = prepare(body, objects, source=label, start_line=first_line)
        resolved_src = src_path.resolve()
        nodes = parse_blocks(
            prepared.text,
            prepared.first_line,
            interps=prepared.interps,
            base_dir=resolved_src.parent,
            include_stack=(resolved_src,),
        )
    except MarkupError as err:
        _stamp(err, label)
        raise
    return cfg, nodes, prepared, src_path


def render(src: str | Path, out: str | Path, *, config: Any = None, **objects: Any) -> Path:
    """Собрать ``.docx`` (или ``.dotx``) из файла разметки ``.gw``.

    Фронтматтер ``+++ … +++`` в начале файла задаёт конфиг (через ``load_config``); без него используется
    ``config`` или пресет по умолчанию (ГОСТ 7.32-2017). Указать одновременно фронтматтер и ``config=`` — ошибка.
    """
    from ..authoring.document import create_document

    cfg, nodes, prepared, src_path = _load_gw(src, config=config, objects=objects)
    label = str(src_path)
    try:
        doc = create_document(cfg)
        state = get_state(doc).copy()
        assign(nodes, state, doc.config.elements.markup)
        setattr(doc, "_markup_state", state)
        render_nodes(
            doc,
            nodes,
            base_dir=src_path.resolve().parent,
            objects=prepared.objects,
            state=state,
        )
        return doc.save(out)
    except MarkupError as err:
        _stamp(err, label)
        raise


def check(src: str | Path, *, config: Any = None) -> tuple[Any, list[Node], MarkupState]:
    """Проверить ``.gw``-файл без сохранения документа: parse + нумерация + ширины таблиц + уровни заголовков."""
    cfg, nodes, _prepared, src_path = _load_gw(src, config=config)
    label = str(src_path)
    state = MarkupState()
    try:
        assign(nodes, state, cfg.elements.markup)
        max_level = cfg.elements.headings.max_level
        for node in nodes:
            node_src = node.source or label
            if isinstance(node, Heading) and node.numbered and node.level > max_level:
                raise MarkupError(
                    f"уровень заголовка {node.level} больше допустимого в конфигурации ({max_level})",
                    line=node.line,
                    source=node_src,
                )
            if isinstance(node, Table):
                try:
                    resolve_widths(node.widths, cfg.body_width_mm, node.line)
                except MarkupError as err:
                    _stamp(err, node_src)
                    raise
    except MarkupError as err:
        _stamp(err, label)
        raise
    return cfg, nodes, state
