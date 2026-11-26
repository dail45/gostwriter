"""Построчный разбор блоков (impl §4.1): текст -> список блочных узлов AST.

Фаза 1: абзацы, заголовки, списки, ``<p>``, ``<point>``, ``<sources>``, ``<note>``, ``<example>``, ``<code>``,
``<toc/>``, ``<pagebreak/>``. Остальные теги спецификации распознаются, но дают «пока не поддерживается».
"""

from __future__ import annotations

import os
import re
import textwrap
from collections.abc import Callable
from pathlib import Path

from ..enums import ListKind
from .ast import (
    UNSET,
    Code,
    Example,
    Formula,
    Heading,
    Inline,
    ListBlock,
    Node,
    Note,
    PageBreak,
    Paragraph,
    Point,
    Toc,
)
from .attrs import (
    BLOCK_TAGS,
    SELF_CLOSING_BLOCK,
    ParsedAttrs,
    locate,
    parse_attrs,
    scan_tag,
)
from .errors import DEFAULT_SOURCE, MarkupError
from .frontmatter import has_frontmatter
from .inline import Joined, parse_inline
from .lists import is_marker_line, parse_list
from .source import SENTINEL_START, InterpMap, prepare, resolve_interps
from .tag_blocks import (
    parse_appendix,
    parse_call,
    parse_callout,
    parse_formula,
    parse_nir,
    parse_where,
)
from .tag_table import parse_figure, parse_table

_TAG_NAME = re.compile(r"</?([a-z][a-z0-9-]*)")
_HEADING = re.compile(r"^(#+)( +)(.*)$")
_HEADING_FLAGS = re.compile(r"^(.*?) +\{([^{}\\]*)\}$")
_TOC_LEVELS = re.compile(r"^([1-9])-([1-9])$")
HEADING_FLAGS = ("unnumbered", "no-toc")

# Дочерние теги: допустимы только внутри/после родителя.
_CHILD_ONLY = {"notes": ("table", "внутри <table>"), "legend": ("figure", "внутри <figure>"), "where": ("formula", "сразу после <formula/>")}

# строка тела: (номер строки, колонка начала текста, текст)
_Body = list[tuple[int, int, str]]


def _stamp_nodes(nodes: list[Node], source: str) -> None:
    for n in nodes:
        if not n.source:
            n.source = source
        _stamp_refs(n, source)


def _stamp_refs(node: Node, source: str) -> None:
    from .numbering import iter_refs, node_inlines

    for inlines in node_inlines(node):
        for ref in iter_refs(inlines):
            if not ref.source:
                ref.source = source


def parse_blocks(
    text: str,
    first_line: int = 1,
    *,
    interps: InterpMap | None = None,
    base_dir: str | Path | None = None,
    include_stack: tuple[Path, ...] = (),
    source_label: str = "",
) -> list[Node]:
    """Разобрать подготовленный текст (``source.prepare``); ``first_line`` — номер первой строки в исходнике."""
    eff_base = Path(base_dir) if base_dir is not None else Path(os.getcwd())
    nodes = _BlockParser(text.split("\n"), first_line, interps, eff_base, include_stack).parse()
    if source_label:
        _stamp_nodes(nodes, source_label)
    return nodes


def _block_tag_name(line: str) -> str | None:
    """Имя блочного тега, если строка начинается с ``<имя`` / ``</имя`` в колонке 0."""
    if not line.startswith("<"):
        return None
    m = _TAG_NAME.match(line)
    return m.group(1) if m and m.group(1) in BLOCK_TAGS else None


class _BlockParser:
    def __init__(
        self,
        lines: list[str],
        first_line: int,
        interps: InterpMap | None = None,
        base_dir: Path | None = None,
        include_stack: tuple[Path, ...] = (),
    ) -> None:
        self.lines = lines
        self.first = first_line
        self.n = len(lines)
        self.i = 0
        self.interps = interps or {}
        self.base_dir = base_dir if base_dir is not None else Path(os.getcwd())
        self.include_stack = include_stack

    def ln(self, idx: int) -> int:
        return self.first + idx

    # --- верхний уровень ---

    def parse(self) -> list[Node]:
        nodes: list[Node] = []
        while self.i < self.n:
            line = self.lines[self.i]
            if not line.strip():
                self.i += 1
            elif self.interps and (line.startswith(f"<{SENTINEL_START}") or line.startswith(f"</{SENTINEL_START}")):
                raise MarkupError("подстановка t-string в имени тега не допускается", line=self.ln(self.i), col=1)
            elif _block_tag_name(line):
                name, attrs, body, start_line = self._read_block_tag()
                if name == "include":
                    nodes.extend(self.h_include(attrs, start_line))
                    continue
                node = _HANDLERS[name](self, name, attrs, body, start_line)
                if isinstance(node, Formula):
                    self._maybe_attach_where(node)
                nodes.append(node)
            elif line.startswith("#") and _HEADING.match(line):
                nodes.append(self.heading())
            elif is_marker_line(line) and not line.startswith(" "):
                nodes.append(self.list_block())
            else:
                nodes.append(self.paragraph())
        return nodes

    def _maybe_attach_where(self, node: Formula) -> None:
        """Если сразу (или через одну пустую строку) идёт ``<where>…</where>``, прикрепить его к формуле."""
        k = self.i
        if k < self.n and not self.lines[k].strip():
            k += 1
        if k < self.n and _block_tag_name(self.lines[k]) == "where":
            self.i = k
            _name, _attrs, where_body, where_line = self._read_block_tag(allow_child="where")
            node.where = parse_where(self, where_body, where_line)

    def _starts_new_block(self, line: str) -> bool:
        return not line.strip() or _block_tag_name(line) is not None or (
            line.startswith("#") and _HEADING.match(line) is not None
        )

    def _collect_until_break(self) -> list[tuple[int, str]]:
        entries = []
        while self.i < self.n and not self._starts_new_block(self.lines[self.i]):
            entries.append((self.ln(self.i), self.lines[self.i]))
            self.i += 1
        return entries

    # --- заголовок / абзац / список ---

    def heading(self) -> Heading:
        idx = self.i
        self.i += 1
        line = self.lines[idx]
        lineno = self.ln(idx)
        m = _HEADING.match(line)
        assert m is not None
        hashes, spaces, rest = m.group(1), m.group(2), m.group(3).rstrip()
        if len(hashes) > 9:
            raise MarkupError("уровень заголовка не может быть больше 9 (#########)", line=lineno, col=1)
        title, flags = rest, []  # type: ignore[var-annotated]
        fm = _HEADING_FLAGS.match(rest)
        if fm is not None:
            title = fm.group(1)
            flags = fm.group(2).split()
            flag_col = len(hashes) + len(spaces) + fm.start(2) + 1
            if not flags:
                raise MarkupError("пустые флаги заголовка {}", line=lineno, col=flag_col)
            for f in flags:
                if f not in HEADING_FLAGS:
                    raise MarkupError(
                        f"неизвестный флаг заголовка «{f}» (допустимы: {', '.join(HEADING_FLAGS)})",
                        line=lineno,
                        col=flag_col,
                    )
        if not title.strip():
            raise MarkupError("пустой заголовок", line=lineno, col=1)
        content = parse_inline(title, "plain", line=lineno, col=len(hashes) + len(spaces) + 1, interps=self.interps)
        no_toc = "no-toc" in flags
        # Библиотека различает только «без номера» и «без номера и вне оглавления»: {no-toc} подразумевает unnumbered.
        return Heading(
            line=lineno,
            level=len(hashes),
            title=content,
            numbered=not ("unnumbered" in flags or no_toc),
            in_toc=not no_toc,
        )

    def list_block(self) -> ListBlock:
        start = self.i
        entries = self._collect_until_break()
        return ListBlock(line=self.ln(start), items=parse_list(entries, ctx="rich", interps=self.interps))

    def paragraph(self) -> Paragraph:
        start = self.i
        entries = self._collect_until_break()
        pieces = [(ln, 1 + (len(raw) - len(raw.lstrip())), raw.strip()) for ln, raw in entries]
        return Paragraph(line=self.ln(start), content=parse_inline(Joined(pieces), "full", interps=self.interps))

    # --- блочные теги ---

    def _read_block_tag(self, *, allow_child: str | None = None) -> tuple[str, ParsedAttrs, _Body, int]:
        lines, n = self.lines, self.n
        start = self.i
        j = start
        text = lines[j]
        tag = scan_tag(text, 0)
        while tag is None:
            j += 1
            if j >= n:
                name = _TAG_NAME.match(lines[start]).group(1)  # type: ignore[union-attr]
                raise MarkupError(f"тег <{name}> не завершён: нет закрывающего «>»", line=self.ln(start), col=1)
            text += "\n" + lines[j]
            tag = scan_tag(text, 0)
        name, start_line = tag.name, self.ln(start)
        if tag.closing:
            raise MarkupError(f"закрывающий тег </{name}> без открывающего", line=start_line, col=1)
        if name in _CHILD_ONLY and name != allow_child:
            raise MarkupError(f"тег <{name}> допустим только {_CHILD_ONLY[name][1]}", line=start_line, col=1)

        rest = text[tag.end:]
        if name in SELF_CLOSING_BLOCK:
            if not tag.self_closing:
                raise MarkupError(f"тег <{name}> должен быть самозакрывающимся: <{name}/>", line=start_line, col=1)
            if rest.strip():
                raise MarkupError(f"после <{name}/> в строке не должно быть текста", line=start_line, col=1)
        elif tag.self_closing:
            raise MarkupError(f"тег <{name}> не может быть самозакрывающимся", line=start_line, col=1)

        aline, acol = locate(text, tag.body_start, start_line, 1)
        attrs = parse_attrs(name, tag.body, line=aline, col=acol, interps=self.interps)

        body: _Body = []
        if name in SELF_CLOSING_BLOCK:
            self.i = j + 1
        else:
            close = f"</{name}>"
            if close in rest:
                k = rest.index(close)
                if rest[k + len(close):].strip():
                    raise MarkupError(f"после </{name}> в строке не должно быть текста", line=self.ln(j), col=1)
                last_start = text.rfind("\n") + 1
                body = [(self.ln(j), tag.end - last_start + 1, rest[:k])]
                self.i = j + 1
            else:
                if rest.strip():
                    raise MarkupError(
                        f"открывающий тег <{name}> должен быть на своей строке "
                        f"(или весь тег — на одной строке: <{name}>…</{name}>)",
                        line=self.ln(j),
                        col=tag.end - (text.rfind("\n") + 1) + 1,
                    )
                k = j + 1
                while k < n and not lines[k].startswith(close):
                    k += 1
                if k >= n:
                    raise MarkupError(f"тег <{name}> не закрыт: нет {close}", line=start_line, col=1)
                if lines[k][len(close):].strip():
                    raise MarkupError(f"после {close} в строке не должно быть текста", line=self.ln(k), col=1)
                body = [(self.ln(x), 1, lines[x]) for x in range(j + 1, k)]
                self.i = k + 1

        return name, attrs, body, start_line

    def block_tag(self) -> Node:
        name, attrs, body, start_line = self._read_block_tag()
        return _HANDLERS[name](self, name, attrs, body, start_line)

    # --- обработчики тегов ---

    def _joined(self, name: str, body: _Body, line: int) -> Joined:
        """Тело «inline»-тега: один абзац, строки склеиваются через пробел; пустая строка внутри — ошибка."""
        rows = list(body)
        while rows and not rows[0][2].strip():
            rows.pop(0)
        while rows and not rows[-1][2].strip():
            rows.pop()
        if not rows:
            raise MarkupError(f"тег <{name}> пуст: ожидался текст", line=line, col=1)
        for ln, _col, text in rows:
            if not text.strip():
                raise MarkupError(f"пустая строка внутри <{name}>: ожидался один абзац", line=ln, col=1)
        return Joined([(ln, col + (len(t) - len(t.lstrip())), t.strip()) for ln, col, t in rows])

    def h_p(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Paragraph:
        return Paragraph(
            line=line,
            content=parse_inline(self._joined(name, body, line), "full", interps=self.interps),
            style=attrs.get("style"),
            align=attrs.get("align"),
        )

    def h_point(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Point:
        return Point(line=line, content=parse_inline(self._joined(name, body, line), "full", interps=self.interps))

    def h_code(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Code:
        lines = textwrap.dedent("\n".join(resolve_interps(t, self.interps) for _l, _c, t in body)).split("\n")
        while lines and not lines[0].strip():
            lines.pop(0)
        while lines and not lines[-1].strip():
            lines.pop()
        if not lines:
            raise MarkupError("листинг <code> пуст", line=line, col=1)
        caption: list[Inline] | None = None
        if "caption" in attrs:
            cl, cc = attrs.pos("caption", (line, 1))
            caption = parse_inline(attrs.get("caption"), "plain", line=cl, col=cc, interps=self.interps)
        return Code(line=line, lines=lines, caption=caption)

    def h_sources(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> ListBlock:
        entries = _dedented_entries(body)
        if not entries:
            raise MarkupError("<sources> пуст: ожидались пункты «- …»", line=line, col=1)
        items = parse_list(
            entries,
            ctx="rich",
            dash_only=True,
            allow_nested=False,
            kind_override=ListKind.BIBLIOGRAPHY,
            interps=self.interps,
        )
        return ListBlock(line=line, items=items, bibliography=True)

    def _labeled(self, name: str, body: _Body, line: int) -> tuple[list[list[Inline]], bool]:
        entries = _dedented_entries(body)
        if not entries:
            raise MarkupError(f"тег <{name}> пуст: ожидался текст или список «- …»", line=line, col=1)
        if is_marker_line(entries[0][1]):
            nodes = parse_list(entries, ctx="rich", dash_only=True, allow_nested=False, interps=self.interps)
            return [n.content for n in nodes], True
        for (l1, _a), (l2, _b) in zip(entries, entries[1:]):
            if l2 != l1 + 1:
                raise MarkupError(
                    f"в <{name}> допустим один абзац или список «- …» (пустая строка внутри)", line=l2 - 1, col=1
                )
        pieces = [(ln, 1 + (len(t) - len(t.lstrip())), t.strip()) for ln, t in entries]
        return [parse_inline(Joined(pieces), "rich", interps=self.interps)], False

    def h_note(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Note:
        items, plural = self._labeled(name, body, line)
        return Note(line=line, items=items, plural=plural)

    def h_example(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Example:
        items, plural = self._labeled(name, body, line)
        return Example(line=line, items=items, plural=plural)

    def h_toc(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> Toc:
        levels = attrs.get("levels")
        if levels is not None:
            m = _TOC_LEVELS.match(levels)
            if m is None or int(m.group(1)) > int(m.group(2)):
                ln, cl = attrs.pos("levels", (line, 1))
                raise MarkupError(f"levels: ожидался диапазон вида 1-3, получено «{levels}»", line=ln, col=cl)
        heading = attrs.get("heading", UNSET)
        if heading == "none":
            heading = None
        return Toc(line=line, levels=levels, heading=heading, placeholder=attrs.get("placeholder"))

    def h_pagebreak(self, name: str, attrs: ParsedAttrs, body: _Body, line: int) -> PageBreak:
        return PageBreak(line=line)

    def h_include(self, attrs: ParsedAttrs, line: int) -> list[Node]:
        pos = attrs.positional
        src = attrs.get("src")
        if pos is not None and src is not None:
            raise MarkupError("в <include> заданы и позиционный путь, и src= (укажите что-то одно)", line=line, col=1)
        raw_path = pos if pos is not None else src
        if raw_path is None or not raw_path.strip():
            raise MarkupError("<include>: укажите путь (<include ch.gw/> или <include src=\"ch.gw\"/>)", line=line, col=1)

        target = Path(raw_path)
        inc_path = (target if target.is_absolute() else self.base_dir / target).resolve()
        if inc_path in self.include_stack:
            raise MarkupError(f"циклическое включение <include>: «{raw_path}»", line=line, col=1)
        try:
            inc_text = inc_path.read_text(encoding="utf-8")
        except OSError as exc:
            raise MarkupError(f"<include>: не удалось прочитать файл «{raw_path}» ({inc_path}): {exc}", line=line, col=1) from None

        inc_label = str(inc_path)
        if has_frontmatter(inc_text):
            raise MarkupError(
                "блок конфигурации +++ запрещён во включаемом файле",
                line=1,
                col=1,
                source=inc_label,
            )
        try:
            prep = prepare(inc_text, source=inc_label)
            return parse_blocks(
                prep.text,
                prep.first_line,
                base_dir=inc_path.parent,
                include_stack=(*self.include_stack, inc_path),
                source_label=inc_label,
            )
        except MarkupError as err:
            if err.source == DEFAULT_SOURCE:
                err.source = inc_label
            raise


def _dedented_entries(body: _Body) -> list[tuple[int, str]]:
    """Непустые строки тела с общим отступом, снятым (для списков внутри тегов)."""
    rows = [(ln, t) for ln, _c, t in body if t.strip()]
    if not rows:
        return []
    cut = min(len(t) - len(t.lstrip(" ")) for _ln, t in rows)
    return [(ln, t[cut:]) for ln, t in rows]


_HANDLERS: dict[str, Callable[..., Node]] = {
    "p": _BlockParser.h_p,
    "point": _BlockParser.h_point,
    "code": _BlockParser.h_code,
    "sources": _BlockParser.h_sources,
    "note": _BlockParser.h_note,
    "example": _BlockParser.h_example,
    "toc": _BlockParser.h_toc,
    "pagebreak": _BlockParser.h_pagebreak,
    "table": parse_table,
    "figure": parse_figure,
    "formula": parse_formula,
    "appendix": parse_appendix,
    "callout": parse_callout,
    "call": parse_call,
    "title-page": parse_nir,
    "executors": parse_nir,
    "abstract": parse_nir,
    "terms": parse_nir,
    "abbreviations": parse_nir,
}
