"""Блочные теги ``<table>`` (с дочерним ``<notes>``) и ``<figure>`` (с дочерними ``<legend>``, ``<note>``).

Обработчики вызываются из ``blocks._BlockParser`` с той же сигнатурой, что и остальные (``parser, name, attrs,
body, line``) и пользуются его ``_joined`` / ``_labeled``.
"""

from __future__ import annotations

import re
from typing import Any

from .ast import Figure, Inline, Table
from .attrs import ParsedAttrs
from .errors import MarkupError
from .inline import Joined, parse_inline
from .tables import parse_aligns, parse_grid, parse_widths

_Body = list[tuple[int, int, str]]
_NOTES_OPEN = re.compile(r"<notes\s*>(.*)$")
_CHILD_OPEN = re.compile(r"<(legend|note)\s*>(.*)$")


def number_attr(attrs: ParsedAttrs) -> tuple[str | None, bool]:
    """``n="3"`` -> ("3", False); ``n=none`` -> (None, True); нет ``n`` -> (None, False)."""
    value = attrs.get("n")
    if value is None:
        return None, False
    if value == "none":
        return None, True
    return value, False


def _plain_attr(attrs: ParsedAttrs, name: str, line: int, interps: Any = None) -> list[Inline] | None:
    if name not in attrs:
        return None
    ln, col = attrs.pos(name, (line, 1))
    return parse_inline(attrs.get(name), "plain", line=ln, col=col, interps=interps)


def _split_notes(parser: Any, rows: list[tuple[int, str]]) -> tuple[list[list[Inline]], list[tuple[int, str]]]:
    """Отделить дочерний ``<notes>`` (после тела) от строк сетки; вернуть (примечания, строки сетки)."""
    for i, (ln, text) in enumerate(rows):
        if not text.startswith("<notes"):
            continue
        m = _NOTES_OPEN.match(text)
        if m is None:
            raise MarkupError("ожидался тег <notes>", line=ln, col=1)
        rest = m.group(1)
        if "</notes>" in rest:
            inner, after = rest.split("</notes>", 1)
            if after.strip():
                raise MarkupError("после </notes> в строке не должно быть текста", line=ln, col=1)
            nbody: _Body = [(ln, m.start(1) + 1, inner)]
            tail = rows[i + 1:]
        else:
            if rest.strip():
                raise MarkupError("тег <notes> должен быть на своей строке", line=ln, col=1)
            j = next((k for k in range(i + 1, len(rows)) if rows[k][1].startswith("</notes>")), None)
            if j is None:
                raise MarkupError("тег <notes> не закрыт: нет </notes>", line=ln, col=1)
            if rows[j][1][len("</notes>"):].strip():
                raise MarkupError("после </notes> в строке не должно быть текста", line=rows[j][0], col=1)
            nbody = [(ln2, 1, t2) for ln2, t2 in rows[i + 1:j]]
            tail = rows[j + 1:]
        for ln2, t2 in tail:
            if t2.strip():
                raise MarkupError("после </notes> в таблице ничего не должно быть", line=ln2, col=1)
        items, _plural = parser._labeled("notes", nbody, ln)
        return items, rows[:i]
    return [], rows


def parse_table(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Table:
    rows = [(ln, text) for ln, _c, text in body]
    notes, grid_rows = _split_notes(parser, rows)
    while grid_rows and not grid_rows[-1][1].strip():
        grid_rows.pop()
    while grid_rows and not grid_rows[0][1].strip():
        grid_rows.pop(0)

    rows_obj = attrs.get("rows")
    grid = parse_grid(grid_rows, has_rows_obj=rows_obj is not None, tag_line=line, interps=parser.interps)

    wl, wc = attrs.pos("widths", (line, 1))
    widths = parse_widths(attrs.get("widths"), grid.ncols, wl, wc)
    aligns = None
    if "align" in attrs:
        al, ac = attrs.pos("align", (line, 1))
        aligns = parse_aligns(attrs.get("align"), grid.ncols, al, ac)

    n, no_number = number_attr(attrs)
    return Table(
        line=line,
        id=attrs.get("id"),
        n=n,
        no_number=no_number,
        title=_plain_attr(attrs, "title", line, parser.interps),
        grid_header=grid.header,
        grid_body=grid.body,
        rows_obj=rows_obj,
        widths=widths,
        aligns=aligns,
        continuation=attrs.get("continuation"),
        unit=attrs.get("unit"),
        no_bottom_border=attrs.get("no-bottom-border", False),
        no_inner_h=attrs.get("no-inner-h", False),
        split_after=attrs.get("split-after"),
        repeat=attrs.get("repeat"),
        spacer=attrs.get("spacer"),
        notes=notes,
        ncols=grid.ncols,
        header_merges=grid.header_merges,
        body_merges=grid.body_merges,
    )


def parse_figure(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Figure:
    caption_pieces: list[tuple[int, int, str]] = []
    children: dict[str, list[Inline]] = {}
    i = 0
    while i < len(body):
        ln, col, text = body[i]
        m = _CHILD_OPEN.match(text)
        if m is None:
            if text.strip():
                caption_pieces.append((ln, col + len(text) - len(text.lstrip()), text.strip()))
            i += 1
            continue
        child, rest = m.group(1), m.group(2)
        close = f"</{child}>"
        if close in rest:
            inner, after = rest.split(close, 1)
            if after.strip():
                raise MarkupError(f"после {close} в строке не должно быть текста", line=ln, col=1)
            inner_body: _Body = [(ln, col + m.start(2), inner)]
            i += 1
        else:
            if rest.strip():
                raise MarkupError(f"тег <{child}> должен быть на своей строке", line=ln, col=1)
            j = next((k for k in range(i + 1, len(body)) if body[k][2].startswith(close)), None)
            if j is None:
                raise MarkupError(f"тег <{child}> не закрыт: нет {close}", line=ln, col=1)
            if body[j][2][len(close):].strip():
                raise MarkupError(f"после {close} в строке не должно быть текста", line=body[j][0], col=1)
            inner_body = body[i + 1:j]
            i = j + 1
        if child in children:
            raise MarkupError(f"тег <{child}> в <figure> указан дважды", line=ln, col=1)
        children[child] = parse_inline(parser._joined(child, inner_body, ln), "rich", interps=parser.interps)

    if not caption_pieces:
        raise MarkupError("у рисунка нет подписи: ожидался текст внутри <figure>", line=line, col=1)
    n, no_number = number_attr(attrs)
    return Figure(
        line=line,
        id=attrs.get("id"),
        n=n,
        no_number=no_number,
        src=attrs.get("src"),
        width_mm=attrs.get("width"),
        caption=parse_inline(Joined(caption_pieces), "rich", interps=parser.interps),
        legend=children.get("legend"),
        note=children.get("note"),
    )
