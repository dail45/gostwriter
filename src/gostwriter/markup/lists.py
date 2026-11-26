"""Построитель дерева списков (impl §4.1.5): строки блока -> ``list[ListNode]``."""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from ..enums import ListKind
from .ast import ListNode
from .errors import MarkupError
from .inline import Joined, parse_inline
from .source import InterpMap

_MARKER = r"(-|[а-яёa-z]\)|\d+\))"
MARKER_RE = re.compile(rf"^( *){_MARKER} +(\S.*?)\s*$")
_EMPTY_MARKER_RE = re.compile(rf"^( *){_MARKER}\s*$")


def is_marker_line(line: str) -> bool:
    """Строка начинается с маркера пункта (``- ``, ``а) ``, ``1) ``) — в том числе с пустым текстом."""
    return MARKER_RE.match(line) is not None or _EMPTY_MARKER_RE.match(line) is not None


def marker_kind(marker: str) -> ListKind:
    if marker == "-":
        return ListKind.DASH
    return ListKind.DIGIT if marker[0].isdigit() else ListKind.LETTER


@dataclass
class _Item:
    node: ListNode
    pieces: list[tuple[int, int, str]]
    text_indent: int


@dataclass
class _Level:
    indent: int
    kind: ListKind
    items: list[ListNode]  # список, в который добавляются узлы (корневой или children родителя)
    last: _Item | None = None


@dataclass
class _Builder:
    ctx: str
    dash_only: bool
    allow_nested: bool
    stack: list[_Level] = field(default_factory=list)
    all_items: list[_Item] = field(default_factory=list)
    root: list[ListNode] = field(default_factory=list)


def parse_list(
    entries: list[tuple[int, str]],
    *,
    ctx: str = "rich",
    dash_only: bool = False,
    allow_nested: bool = True,
    kind_override: ListKind | None = None,
    interps: InterpMap | None = None,
) -> list[ListNode]:
    """Построить дерево списка из пар ``(номер строки, строка с отступом)``.

    ``dash_only`` — допустим только маркер ``-`` (``<sources>``, ``<note>``); ``allow_nested`` — вложенные уровни;
    ``kind_override`` — заменить вид каждого пункта (``BIBLIOGRAPHY`` для ``<sources>``).
    """
    b = _Builder(ctx, dash_only, allow_nested)
    for lineno, raw in entries:
        line = raw.rstrip()
        m = MARKER_RE.match(line)
        if m is not None:
            _add_item(b, lineno, m, kind_override)
        elif _EMPTY_MARKER_RE.match(line):
            raise MarkupError("пустой пункт списка: после маркера нет текста", line=lineno, col=len(line) + 1)
        else:
            _add_continuation(b, lineno, line)
    for item in b.all_items:
        item.node.content = parse_inline(Joined(item.pieces), ctx, interps=interps)
    return b.root


def _add_item(b: _Builder, lineno: int, m: re.Match[str], kind_override: ListKind | None) -> None:
    d = len(m.group(1))
    marker = m.group(2)
    kind = marker_kind(marker)
    if b.dash_only and kind is not ListKind.DASH:
        raise MarkupError(f"здесь допустимы только пункты «- …», найден маркер «{marker}»", line=lineno, col=d + 1)
    node = ListNode(kind=kind_override or kind, content=[], line=lineno)
    text_col = m.start(3) + 1
    item = _Item(node, [(lineno, text_col, m.group(3))], m.start(3))

    if not b.stack:
        if d != 0:
            raise MarkupError("первый пункт списка должен начинаться с первой колонки", line=lineno, col=1)
        b.stack.append(_Level(0, kind, b.root))
    else:
        while len(b.stack) > 1 and d < b.stack[-1].indent:
            b.stack.pop()
        top = b.stack[-1]
        if d < top.indent:
            raise MarkupError("отступ пункта меньше отступа первого пункта списка", line=lineno, col=1)
        if d > top.indent:
            parent = top.last
            assert parent is not None
            if not b.allow_nested:
                raise MarkupError("вложенные пункты здесь не допускаются", line=lineno, col=d + 1)
            if parent.node.children:
                raise MarkupError("непоследовательный отступ вложенного пункта", line=lineno, col=d + 1)
            if d - top.indent < 2:
                raise MarkupError(
                    "вложенный пункт должен иметь отступ не менее 2 пробелов относительно родителя",
                    line=lineno,
                    col=d + 1,
                )
            b.stack.append(_Level(d, kind, parent.node.children))
        elif kind is not top.kind:
            raise MarkupError(
                "на одном уровне списка смешаны виды маркеров (соседние пункты должны быть одного вида)",
                line=lineno,
                col=d + 1,
            )
    level = b.stack[-1]
    level.items.append(node)
    level.last = item
    b.all_items.append(item)


def _add_continuation(b: _Builder, lineno: int, line: str) -> None:
    if not b.stack:
        raise MarkupError("ожидался пункт списка", line=lineno, col=1)
    indent = len(line) - len(line.lstrip(" "))
    for x in range(len(b.stack) - 1, -1, -1):
        last = b.stack[x].last
        if last is not None and indent >= last.text_indent:
            del b.stack[x + 1:]
            last.pieces.append((lineno, indent + 1, line.strip()))
            return
    raise MarkupError(
        "строка внутри списка без маркера должна иметь отступ не меньше текста пункта",
        line=lineno,
        col=1,
    )
