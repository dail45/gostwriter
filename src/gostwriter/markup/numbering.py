"""Автонумерация и разрешение ссылок (impl §5): проход по AST в порядке документа.

Состояние ``MarkupState`` хранится на документе (``doc._markup_state``) и продолжается между вызовами ``write()``.
Смешение ``write()`` с ручными ``doc.add_table(caption_num=…)`` счётчики не видят — в таком случае указывайте ``n=``.
"""

from __future__ import annotations

import copy
from collections.abc import Iterator
from dataclasses import dataclass, field
from typing import Any

from .ast import (
    Appendix,
    Callout,
    Code,
    Example,
    Figure,
    Footnote,
    Formula,
    Heading,
    Inline,
    ListBlock,
    ListNode,
    Merge,
    Node,
    Note,
    Paragraph,
    Point,
    Ref,
    Styled,
    Table,
)
from .errors import DEFAULT_SOURCE, MarkupError

_KINDS = {Table: "table", Figure: "figure", Formula: "formula", Appendix: "appendix"}
_KIND_RU = {"table": "таблица", "figure": "рисунок", "formula": "формула", "appendix": "приложение"}


@dataclass
class MarkupState:
    """Счётчики и ``id`` -> (вид, номер); ``section`` — номер текущего нумерованного раздела 1 уровня."""

    section: int = 0
    counters: dict[str, int] = field(default_factory=lambda: {"table": 0, "figure": 0, "formula": 0})
    in_appendix: bool = False
    appendix_code: str | None = None
    appendix_index: int = 0
    appendix_counters: dict[str, int] = field(default_factory=lambda: {"table": 0, "figure": 0, "formula": 0})
    ids: dict[str, tuple[str, str | None]] = field(default_factory=dict)

    def copy(self) -> "MarkupState":
        return copy.deepcopy(self)


def get_state(doc: Any) -> MarkupState:
    """Состояние разметки документа (создаётся лениво)."""
    state = getattr(doc, "_markup_state", None)
    if state is None:
        state = MarkupState()
        doc._markup_state = state
    return state


# --- обход inline-содержимого ------------------------------------------------------------------------


def node_inlines(node: Node) -> Iterator[list[Inline]]:
    """Все списки строчных узлов блока (для поиска ``<ref>``)."""
    if isinstance(node, Heading):
        yield node.title
    elif isinstance(node, (Paragraph, Point)):
        yield node.content
    elif isinstance(node, ListBlock):
        yield from _list_inlines(node.items)
    elif isinstance(node, (Note, Example)):
        yield from node.items
    elif isinstance(node, Code):
        if node.caption is not None:
            yield node.caption
    elif isinstance(node, Table):
        if node.title is not None:
            yield node.title
        for row in list(node.grid_header) + list(node.grid_body or []):
            for cell in row:
                if not isinstance(cell.content, Merge):
                    yield cell.content
        yield from node.notes
    elif isinstance(node, Figure):
        yield node.caption
        if node.legend is not None:
            yield node.legend
        if node.note is not None:
            yield node.note
    elif isinstance(node, Formula):
        for symbol, _text in node.where or []:
            yield symbol
    elif isinstance(node, Appendix):
        yield node.title
    elif isinstance(node, Callout):
        yield from node.paragraphs


def _list_inlines(items: list[ListNode]) -> Iterator[list[Inline]]:
    for item in items:
        yield item.content
        yield from _list_inlines(item.children)


def iter_refs(inlines: list[Inline]) -> Iterator[Ref]:
    for node in inlines:
        if isinstance(node, Ref):
            yield node
        elif isinstance(node, (Styled, Footnote)):
            yield from iter_refs(node.children)


# --- проход нумерации --------------------------------------------------------------------------------


def assign(nodes: list[Node], state: MarkupState, spec: Any) -> None:
    """Проставить ``node.number`` (Table/Figure/Formula/Appendix), зарегистрировать ``id`` и проверить ``<ref>``.

    ``spec`` — ``MarkupSpec`` (``numbering``, ``number_sep``). Состояние изменяется на месте.
    """
    sep = spec.number_sep
    by_section = spec.numbering == "by_section"

    for node in nodes:
        if isinstance(node, Heading):
            if node.numbered and node.level == 1:
                state.section += 1
                state.in_appendix = False
                state.appendix_code = None
                if by_section:
                    state.counters = {k: 0 for k in state.counters}
            continue

        kind = _KINDS.get(type(node))
        if kind is None:
            continue

        if isinstance(node, Appendix):
            code = node.code if node.code is not None else _appendix_code(state.appendix_index)
            state.appendix_index += 1
            state.in_appendix = True
            state.appendix_code = code
            state.appendix_counters = {k: 0 for k in state.appendix_counters}
            node.number = code
        elif isinstance(node, (Table, Figure, Formula)):
            if node.no_number:
                node.number = None
            elif node.n is not None:
                node.number = node.n  # явный номер: счётчик не двигается
            else:
                node.number = _next_number(state, kind, node.line, sep, by_section, node.source)
        else:  # pragma: no cover
            continue

        if node.id is not None:
            if node.id in state.ids:
                raise MarkupError(
                    f"повторяющийся id «{node.id}» ({_KIND_RU[state.ids[node.id][0]]} уже объявлена ранее)",
                    line=node.line,
                    col=1,
                    source=node.source or DEFAULT_SOURCE,
                )
            state.ids[node.id] = (kind, node.number)

    check_refs(nodes, state)


def _appendix_code(index: int) -> str:
    from ..authoring.nir_elements import gost_appendix_code

    return gost_appendix_code(index)


def _next_number(state: MarkupState, kind: str, line: int, sep: str, by_section: bool, source: str = "") -> str:
    if state.in_appendix:
        state.appendix_counters[kind] += 1
        return f"{state.appendix_code}{sep}{state.appendix_counters[kind]}"
    if by_section:
        if state.section == 0:
            raise MarkupError(
                f"{_KIND_RU[kind]} до первого нумерованного раздела: при numbering=by_section номер "
                "строится из номера раздела (поставьте заголовок «# …» выше или задайте n=…)",
                line=line,
                col=1,
                source=source or DEFAULT_SOURCE,
            )
        state.counters[kind] += 1
        return f"{state.section}{sep}{state.counters[kind]}"
    state.counters[kind] += 1
    return str(state.counters[kind])


def check_refs(nodes: list[Node], state: MarkupState) -> None:
    """Каждая ``<ref>`` обязана указывать на известный ``id`` с номером; ошибка — с позицией ссылки."""
    for node in nodes:
        for inlines in node_inlines(node):
            for ref in iter_refs(inlines):
                resolve_ref(ref, state.ids)


def resolve_ref(ref: Ref, ids: dict[str, tuple[str, str | None]]) -> str:
    """Номер объекта по ссылке; ссылка на приложение даёт его код."""
    src = ref.source or DEFAULT_SOURCE
    entry = ids.get(ref.target)
    if entry is None:
        raise MarkupError(f"<ref/>: неизвестный id «{ref.target}»", line=ref.line, col=ref.col, source=src)
    number = entry[1]
    if number is None:
        raise MarkupError(
            f"<ref/>: у объекта «{ref.target}» нет номера (n=none), ссылаться на него нельзя",
            line=ref.line,
            col=ref.col,
            source=src,
        )
    return number


__all__ = ["MarkupState", "assign", "check_refs", "get_state", "iter_refs", "node_inlines", "resolve_ref"]
