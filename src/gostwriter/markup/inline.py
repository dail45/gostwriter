"""Строчная разметка (impl §4.4): посимвольный токенизатор со стеком -> ``list[Inline]``.

Контексты (``ctx``):
  * ``full``  — обычный абзац, ``<p>``, ``<point>``: всё, включая ``<fn>``;
  * ``rich``  — пункты списков, ячейки, подписи, примечания: всё, кроме ``<fn>``;
  * ``plain`` — заголовки, названия, подписи листингов: только текст, экранирование и ``<ref/>``.
Внутри ``<fn>`` допустим только текст и ``<ref/>`` (текст сноски плоский).
"""

from __future__ import annotations

import re
from bisect import bisect_right
from collections.abc import Iterable
from dataclasses import dataclass, field

from .ast import Dash, Footnote, Inline, Ref, Styled, Text
from .attrs import BLOCK_TAGS, INLINE_TAGS, ParsedAttrs, parse_attrs, scan_tag
from .errors import MarkupError
from .source import (
    SENTINEL_RE,
    SENTINEL_START,
    InterpMap,
    format_interp,
    resolve_interps,
)

ESCAPABLE = frozenset("\\*`<>|^-@{}")
_SPECIAL = re.compile(r"[\\*`<\ue000-]")
_ID = re.compile(r"[\w:.-]+")
_CTX_WHERE = {
    "plain": "заголовках, названиях и подписях (там допустимы только текст, экранирование и <ref/>)",
}


class Joined:
    """Склеенный текст нескольких строк (через пробел) с картой смещение -> (строка, колонка) исходника."""

    def __init__(self, pieces: Iterable[tuple[int, int, str]]) -> None:
        parts: list[str] = []
        self._offsets: list[int] = []
        self._marks: list[tuple[int, int]] = []
        pos = 0
        for line, col, piece in pieces:
            self._offsets.append(pos)
            self._marks.append((line, col))
            parts.append(piece)
            pos += len(piece) + 1
        self.text = " ".join(parts)

    @classmethod
    def single(cls, text: str, line: int, col: int = 1) -> "Joined":
        return cls([(line, col, text)])

    def locate(self, idx: int) -> tuple[int, int]:
        if not self._offsets:
            return (1, 1 + idx)
        k = max(bisect_right(self._offsets, idx) - 1, 0)
        line, col = self._marks[k]
        return line, col + (idx - self._offsets[k])


@dataclass
class _Frame:
    kind: str  # "root" | "star" | "tag"
    pos: int = 0
    children: list[Inline] = field(default_factory=list)
    stars: int = 0
    tag: str = ""
    attrs: ParsedAttrs | None = None


def parse_inline(
    src: Joined | str,
    ctx: str = "full",
    *,
    line: int = 1,
    col: int = 1,
    interps: InterpMap | None = None,
) -> list[Inline]:
    """Разобрать строчную разметку. ``src`` — строка (позиция ``line:col``) или ``Joined`` многострочного абзаца."""
    if isinstance(src, str):
        src = Joined.single(src, line, col)
    return _Parser(src, ctx, interps).run()


def append_inline(children: list[Inline], node: Inline) -> None:
    """Добавить узел, склеивая соседние ``Text``."""
    if isinstance(node, Text):
        if not node.text:
            return
        if children and isinstance(children[-1], Text):
            children[-1].text += node.text
            return
        children.append(Text(node.text))
        return
    children.append(node)


class _Parser:
    def __init__(self, src: Joined, ctx: str, interps: InterpMap | None = None) -> None:
        self.src = src
        self.text = src.text
        self.ctx = ctx
        self.interps = interps or {}
        self.stack: list[_Frame] = [_Frame("root")]

    # --- утилиты ---

    def err(self, msg: str, idx: int) -> MarkupError:
        line, col = self.src.locate(idx)
        return MarkupError(msg, line=line, col=col)

    def top(self) -> _Frame:
        return self.stack[-1]

    def add_text(self, s: str) -> None:
        append_inline(self.top().children, Text(s))

    def in_fn(self) -> bool:
        return any(f.kind == "tag" and f.tag == "fn" for f in self.stack)

    def forbid_markup(self, what: str, idx: int) -> None:
        if self.ctx == "plain":
            raise self.err(f"{what} не допускается в {_CTX_WHERE['plain']}", idx)
        if self.in_fn():
            raise self.err(f"{what} не допускается внутри <fn>: текст сноски плоский", idx)

    # --- основной цикл ---

    def run(self) -> list[Inline]:
        text, n, i = self.text, len(self.text), 0
        while i < n:
            m = _SPECIAL.search(text, i)
            if m is None:
                self.add_text(text[i:])
                break
            if m.start() > i:
                self.add_text(text[i:m.start()])
            i = m.start()
            ch = text[i]
            if ch == "\\":
                i = self.escape(i)
            elif ch == "*":
                i = self.stars(i)
            elif ch == "`":
                i = self.code(i)
            elif ch == "-":
                i = self.dash(i)
            elif ch == SENTINEL_START:
                i = self.interp(i)
            else:
                i = self.angle(i)
        return self.finish()

    def interp(self, i: int) -> int:
        if self.interps:
            m = SENTINEL_RE.match(self.text, i)
            if m is not None and m.group(1) in self.interps:
                self.add_text(format_interp(self.interps, m.group(1)))
                return m.end()
        self.add_text(self.text[i])
        return i + 1

    def escape(self, i: int) -> int:
        if i + 1 >= len(self.text):
            raise self.err("экранирование «\\» в конце текста", i)
        nxt = self.text[i + 1]
        if nxt not in ESCAPABLE:
            raise self.err(f"недопустимое экранирование «\\{nxt}» (допустимы: \\ * ` < > | ^ - @ {{ }})", i)
        self.add_text(nxt)
        return i + 2

    def dash(self, i: int) -> int:
        """``--`` -> ``Dash``: «em» между пробелами (` -- `), «range» между цифрами (``1--5``); иначе литерал.

        Серия из трёх и более дефисов и одиночный «-» — литералы; экранированные дефисы (backslash + «-»)
        разбираются как экранирование и сюда не попадают.
        """
        text, n = self.text, len(self.text)
        j = i
        while j < n and text[j] == "-":
            j += 1
        if j - i == 2:
            prev = text[i - 1] if i > 0 else ""
            nxt = text[j] if j < n else ""
            kind = None
            if prev == " " and nxt == " ":
                kind = "em"
            elif prev.isdigit() and nxt.isdigit():
                kind = "range"
            if kind is not None:
                append_inline(self.top().children, Dash(kind))
                return j
        self.add_text(text[i:j])
        return j

    def code(self, i: int) -> int:
        self.forbid_markup("`код`", i)
        j = self.text.find("`", i + 1)
        if j < 0:
            raise self.err("не закрыт обратный апостроф «`»", i)
        content = resolve_interps(self.text[i + 1:j], self.interps)
        if not content:
            raise self.err("пустой фрагмент кода ``", i)
        append_inline(self.top().children, Styled([Text(content)], style="inline_code"))
        return j + 1

    # --- * / ** / *** ---

    def stars(self, i: int) -> int:
        text, n = self.text, len(self.text)
        j = i
        while j < n and text[j] == "*":
            j += 1
        k = j - i
        can_open = j < n and not text[j].isspace()
        can_close = i > 0 and not text[i - 1].isspace()
        if k > 3:
            self.add_text(text[i:j])
            return j
        chunks = {1: [1], 2: [2], 3: [2, 1]}[k]
        if can_close and self.close_star(chunks[0], i, j):
            for c in chunks[1:]:
                if not self.close_star(c, i, j):
                    self.add_text("*" * c)
            return j
        if can_open:
            for c in {1: [1], 2: [2], 3: [1, 2]}[k]:
                self.stack.append(_Frame("star", pos=i, stars=c))
        else:
            self.add_text(text[i:j])
        return j

    def close_star(self, c: int, i: int, after: int) -> bool:
        t = next((x for x in range(len(self.stack) - 1, 0, -1)
                  if self.stack[x].kind == "star" and self.stack[x].stars == c), None)
        if t is None:
            return False
        above = self.stack[t + 1:]
        marks = "*" * c
        for f in above:
            if f.kind == "tag":
                raise self.err(f"пересечение разметки: «{marks}» закрывается внутри незакрытого <{f.tag}>", i)
        if above and "*" in self.text[after:]:
            raise self.err(f"пересечение разметки «{marks}» и «{'*' * above[-1].stars}»", i)
        while len(self.stack) > t + 1:
            self.dissolve()
        frame = self.stack[t]
        self.forbid_markup(f"выделение {marks}…{marks}", frame.pos)
        self.stack.pop()
        node = Styled(frame.children, bold=True) if c == 2 else Styled(frame.children, italic=True)
        append_inline(self.top().children, node)
        return True

    def dissolve(self) -> None:
        """Непарный ``*`` -> литерал: открывающий фрейм заменяется текстом ``*`` + его содержимым."""
        frame = self.stack.pop()
        parent = self.top()
        append_inline(parent.children, Text("*" * frame.stars))
        for node in frame.children:
            append_inline(parent.children, node)

    # --- теги ---

    def angle(self, i: int) -> int:
        text = self.text
        nxt = text[i + 1] if i + 1 < len(text) else ""
        if self.interps and (nxt == SENTINEL_START or text.startswith(f"</{SENTINEL_START}", i)):
            raise self.err("подстановка t-string в имени тега не допускается", i)
        if not (nxt == "/" or "a" <= nxt <= "z"):
            self.add_text("<")
            return i + 1
        tag = scan_tag(text, i)
        if tag is None:
            raise self.err("незакрытый или некорректный тег (нет «>»)", i)
        name = tag.name
        if name in BLOCK_TAGS:
            if tag.closing:
                raise self.err(f"закрывающий тег </{name}> без открывающего", i)
            raise self.err(f"тег <{name}> должен начинаться с новой строки", i)
        if name not in INLINE_TAGS:
            raise self.err(f"неизвестный тег <{name}>", i)
        if tag.closing:
            if tag.body.strip():
                raise self.err(f"в закрывающем теге </{name}> не должно быть атрибутов", i)
            self.close_tag(name, i)
            return tag.end
        self.open_tag(tag, i)
        return tag.end

    def open_tag(self, tag, i: int) -> None:
        name = tag.name
        if name != "ref":
            self.forbid_markup(f"тег <{name}>", i)
        if name == "fn" and self.ctx != "full":
            raise self.err("<fn> разрешена только в абзацах (обычный, <p>, <point>)", i)
        line, col = self.src.locate(tag.body_start)
        attrs = parse_attrs(name, tag.body, line=line, col=col, inline=True, interps=self.interps)
        if name == "ref":
            if not tag.self_closing:
                raise self.err("<ref ID/> должен быть самозакрывающимся", i)
            target = attrs.positional
            if target is None:
                raise self.err("<ref/>: не указан id (<ref tab:kpi/>)", i)
            if _ID.fullmatch(target) is None:
                raise self.err(f"<ref/>: некорректный id «{target}»", i)
            ln, cl = self.src.locate(i)
            append_inline(self.top().children, Ref(target, ln, cl))
            return
        if attrs.positional is not None:
            raise self.err(f"тег <{name}> не принимает позиционных аргументов", i)
        if tag.self_closing:
            raise self.err(f"тег <{name}> не может быть самозакрывающимся", i)
        self.stack.append(_Frame("tag", pos=i, tag=name, attrs=attrs))

    def close_tag(self, name: str, i: int) -> None:
        t = next((x for x in range(len(self.stack) - 1, 0, -1)
                  if self.stack[x].kind == "tag" and self.stack[x].tag == name), None)
        if t is None:
            raise self.err(f"закрывающий тег </{name}> без открывающего", i)
        for f in self.stack[t + 1:]:
            if f.kind == "tag":
                raise self.err(f"пересечение тегов: <{f.tag}> не закрыт до </{name}>", i)
        while len(self.stack) > t + 1:
            self.dissolve()
        frame = self.stack.pop()
        append_inline(self.top().children, _tag_node(frame))

    def finish(self) -> list[Inline]:
        while len(self.stack) > 1:
            if self.top().kind == "star":
                self.dissolve()
            else:
                f = self.top()
                raise self.err(f"тег <{f.tag}> не закрыт", f.pos)
        return self.stack[0].children


def _tag_node(frame: _Frame) -> Inline:
    name, a, ch = frame.tag, frame.attrs, frame.children
    if name == "sup":
        return Styled(ch, sup=True)
    if name == "sub":
        return Styled(ch, sub=True)
    if name == "term":
        return Styled(ch, style="term_bold")
    if name == "sp":
        return Styled(ch, style="letter_spaced")
    if name == "fn":
        return Footnote(ch)
    assert a is not None  # span
    return Styled(
        ch,
        bold=a.get("bold"),
        italic=a.get("italic"),
        underline=a.get("underline"),
        caps=a.get("caps"),
        style=a.get("style"),
        font_name=a.get("font"),
        size_pt=a.get("size"),
    )
