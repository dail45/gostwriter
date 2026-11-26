"""Блочные теги фазы 4: ``<formula>`` + ``<where>``, ``<appendix>``, ``<callout>``, ``<call>`` и НИР-теги."""

from __future__ import annotations

import re
from typing import Any

from ..authoring.nir_elements import validate_appendix_code
from .ast import Appendix, Call, Callout, Formula, Inline, Nir
from .attrs import ParsedAttrs
from .errors import MarkupError
from .inline import Joined, parse_inline
from .lists import is_marker_line
from .source import resolve_interps
from .tables import split_row
from .tag_table import number_attr

_Body = list[tuple[int, int, str]]
_HEADING_RE = re.compile(r"^(#+)( +)(.*)$")


def parse_formula(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Formula:
    n, no_number = number_attr(attrs)
    return Formula(
        line=line,
        id=attrs.get("id"),
        n=n,
        no_number=no_number,
        omml=attrs.get("omml"),
        punct=attrs.get("punct", ""),
    )


def parse_where(parser: Any, body: _Body, line: int) -> list[tuple[list[Inline], str]]:
    """Разобрать 2-колоночную сетку экспликации ``<where>``: ``символ | расшифровка``."""
    rows = [(ln, col, text) for ln, col, text in body]
    while rows and not rows[0][2].strip():
        rows.pop(0)
    while rows and not rows[-1][2].strip():
        rows.pop()
    if not rows:
        raise MarkupError("блок <where> пуст: ожидались строки вида «символ | описание»", line=line, col=1)

    items: list[tuple[list[Inline], str]] = []
    for ln, col0, text in rows:
        if not text.strip():
            raise MarkupError("пустая строка внутри <where>", line=ln, col=1)
        cells = split_row(text)
        if len(cells) != 2:
            raise MarkupError(
                f"в строке <where> ожидалось 2 колонки через «|» (символ | описание), получено {len(cells)}",
                line=ln,
                col=col0,
            )
        sym_raw, sym_col = cells[0]
        desc_raw, desc_col = cells[1]
        if not sym_raw:
            raise MarkupError("в <where> пустой символ перед «|»", line=ln, col=col0)
        if not desc_raw:
            raise MarkupError("в <where> пустое описание после «|»", line=ln, col=col0 + desc_col - 1)
        sym_inlines = parse_inline(sym_raw, "rich", line=ln, col=col0 + sym_col - 1, interps=parser.interps)
        desc = resolve_interps(desc_raw, parser.interps).replace("\\|", "|")
        items.append((sym_inlines, desc))
    return items


def parse_appendix(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Appendix:
    code: str | None = attrs.get("code")
    if code is not None:
        cl, cc = attrs.pos("code", (line, 1))
        try:
            code = validate_appendix_code(code)
        except ValueError as exc:
            raise MarkupError(str(exc), line=cl, col=cc) from None
    title = parse_inline(parser._joined(name, body, line), "plain", interps=parser.interps)
    return Appendix(
        line=line,
        code=code,
        status=attrs.get("status"),
        title=title,
        id=attrs.get("id"),
    )


def parse_callout(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Callout:
    rows = [(ln, col, t) for ln, col, t in body]
    while rows and not rows[0][2].strip():
        rows.pop(0)
    while rows and not rows[-1][2].strip():
        rows.pop()
    if not rows:
        raise MarkupError("тег <callout> пуст: ожидались абзацы текста", line=line, col=1)

    non_empty = [t for _ln, _col, t in rows if t.strip()]
    cut = min(len(t) - len(t.lstrip(" ")) for t in non_empty)

    paragraphs: list[list[Inline]] = []
    cur: list[tuple[int, int, str]] = []

    def flush() -> None:
        if cur:
            paragraphs.append(parse_inline(Joined(cur), "rich", interps=parser.interps))
            cur.clear()

    for ln, col0, raw in rows:
        if not raw.strip():
            flush()
            continue
        text = raw[cut:] if len(raw) >= cut else raw.lstrip(" ")
        stripped = text.strip()
        if not cur:
            if stripped.startswith("<") and re.match(r"</?[a-z]", stripped):
                raise MarkupError(
                    "в <callout> в v1 допустимы только обычные абзацы (без вложенных тегов-блоков)",
                    line=ln,
                    col=col0 + cut,
                )
            if stripped.startswith("#") and _HEADING_RE.match(stripped):
                raise MarkupError(
                    "в <callout> в v1 допустимы только обычные абзацы (без заголовков)",
                    line=ln,
                    col=col0 + cut,
                )
            if is_marker_line(text.lstrip(" ")):
                raise MarkupError(
                    "в <callout> в v1 допустимы только обычные абзацы (без списков)",
                    line=ln,
                    col=col0 + cut,
                )
        lead = len(raw) - len(raw.lstrip(" "))
        cur.append((ln, col0 + lead, stripped))
    flush()

    return Callout(
        line=line,
        title=attrs.get("title"),
        width_mm=attrs.get("width"),
        paragraphs=paragraphs,
    )


def parse_call(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Call:
    return Call(line=line, fn=attrs.get("fn"))


def parse_nir(parser: Any, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Nir:
    extra: dict[str, Any] = {}
    if "heading" in attrs:
        extra["heading"] = attrs.get("heading")
    if "in-toc" in attrs:
        extra["in_toc"] = attrs.get("in-toc")
    return Nir(line=line, kind=name, data=attrs.get("data"), attrs=extra)
