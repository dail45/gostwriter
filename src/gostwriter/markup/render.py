"""AST -> вызовы ``doc.add_*`` (impl §6). Своей вёрстки нет: только публичный API ``GostDocument``.

Фаза 1: абзацы, ``<p>``, заголовки, ``<point>``, списки, ``<sources>``, ``<note>``, ``<example>``, ``<code>``,
``<toc/>``, ``<pagebreak/>``. Строчная разметка сводится к простейшему эквивалентному ``TextContent``:
один run без свойств -> ``str``, иначе список ``str`` / ``Span``.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Callable

from ..authoring.lists import ListItem
from ..authoring.text import Span, TextContent
from .ast import (
    UNSET,
    Code,
    Dash,
    Example,
    Footnote,
    Heading,
    Inline,
    ListBlock,
    ListNode,
    Node,
    Note,
    PageBreak,
    Paragraph,
    Point,
    Ref,
    Styled,
    Text,
    Toc,
)
from .errors import MarkupError

_PROP_FIELDS = ("bold", "italic", "underline", "size_pt", "font_name")


class _Content:
    """Свёртка ``list[Inline]`` в ``TextContent`` / ``str`` с учётом конфига (тире, свойства Span)."""

    def __init__(self, cfg: Any) -> None:
        self.cfg = cfg
        markup = getattr(cfg.elements, "markup", None)
        self.typographic = getattr(markup, "typographic_dash", True)

    def dash(self, kind: str) -> str:
        if not self.typographic:
            return "--"
        return self.cfg.dash_char if kind == "em" else self.cfg.range_dash_char

    def segments(self, inlines: list[Inline], line: int) -> list[tuple[str, dict[str, Any]]]:
        out: list[tuple[str, dict[str, Any]]] = []
        self._walk(inlines, {}, out, line)
        return out

    def _walk(self, inlines: list[Inline], props: dict[str, Any], out: list, line: int) -> None:
        for node in inlines:
            if isinstance(node, Text):
                self._emit(out, node.text, props)
            elif isinstance(node, Dash):
                self._emit(out, self.dash(node.kind), props)
            elif isinstance(node, Styled):
                self._walk(node.children, self._merge(props, node, line), out, line)
            elif isinstance(node, Ref):
                raise MarkupError("ссылки <ref/> пока не поддерживаются рендером", line=node.line, col=node.col)
            elif isinstance(node, Footnote):
                raise MarkupError("сноски <fn> пока не поддерживаются рендером", line=line)
            else:  # pragma: no cover
                raise MarkupError(f"неизвестный строчный узел {type(node).__name__}", line=line)

    @staticmethod
    def _emit(out: list, text: str, props: dict[str, Any]) -> None:
        if not text:
            return
        if out and out[-1][1] == props:
            out[-1] = (out[-1][0] + text, props)
        else:
            out.append((text, props))

    @staticmethod
    def _merge(props: dict[str, Any], node: Styled, line: int) -> dict[str, Any]:
        """Свойства по пути вложенности: внутренние перекрывают внешние; два разных символьных стиля — ошибка."""
        new = dict(props)
        if node.style is not None:
            if new.get("style") not in (None, node.style):
                raise MarkupError(
                    f"два разных символьных стиля в одном фрагменте: «{new['style']}» и «{node.style}»", line=line
                )
            new["style"] = node.style
        for name in _PROP_FIELDS:
            value = getattr(node, name)
            if value is not None:
                new[name] = value
        for name in ("sup", "sub"):
            if getattr(node, name):
                new[name] = True
        if node.caps is not None:
            new["all_caps"] = node.caps
        return new

    def content(self, inlines: list[Inline], line: int) -> TextContent:
        segs = self.segments(inlines, line)
        if not segs:
            return ""
        if len(segs) == 1 and not segs[0][1]:
            return segs[0][0]
        return [text if not props else Span(text, **props) for text, props in segs]

    def plain(self, inlines: list[Inline], line: int) -> str:
        return "".join(text for text, _props in self.segments(inlines, line))


class _Renderer:
    def __init__(self, doc: Any, base_dir: Path, objects: dict[str, Any]) -> None:
        self.doc = doc
        self.cfg = doc.config
        self.base_dir = base_dir
        self.objects = objects
        self.c = _Content(self.cfg)
        self.line = 0
        self._dispatch: dict[type, Callable[[Any], None]] = {
            Heading: self.heading,
            Paragraph: self.paragraph,
            Point: self.point,
            ListBlock: self.list_block,
            Note: self.note,
            Example: self.example,
            Code: self.code,
            Toc: self.toc,
            PageBreak: self.pagebreak,
        }

    def node(self, node: Node) -> None:
        self.line = node.line
        handler = self._dispatch.get(type(node))
        if handler is None:
            raise MarkupError(f"узел {type(node).__name__} пока не поддерживается рендером", line=node.line)
        handler(node)

    # --- узлы ---

    def heading(self, node: Heading) -> None:
        title = self.c.plain(node.title, node.line)
        if node.numbered:
            max_level = self.cfg.elements.headings.max_level
            if node.level > max_level:
                raise MarkupError(
                    f"уровень заголовка {node.level} больше допустимого в конфигурации ({max_level})", line=node.line
                )
            self.doc.add_heading(title, node.level)
            return
        kwargs: dict[str, Any] = {"numbered": False}
        if not node.in_toc:
            kwargs["in_toc"] = False
        self.doc.add_heading(title, node.level, **kwargs)

    def paragraph(self, node: Paragraph) -> None:
        kwargs: dict[str, Any] = {}
        if node.align is not None:
            kwargs["align"] = node.align
        content = self.c.content(node.content, node.line)
        if node.style is not None:
            self.doc.add_text(content, style=node.style, **kwargs)
        else:
            self.doc.add_text(content, **kwargs)

    def point(self, node: Point) -> None:
        self.doc.add_point(self.c.content(node.content, node.line))

    def _list_items(self, nodes: list[ListNode], line: int) -> list[Any]:
        items: list[Any] = []
        for n in nodes:
            content = self.c.content(n.content, n.line or line)
            if n.children:
                items.append(ListItem(content, self._list_items(n.children, line), n.children[0].kind))
            else:
                items.append(content)
        return items

    def list_block(self, node: ListBlock) -> None:
        items = self._list_items(node.items, node.line)
        if node.bibliography:
            self.doc.add_bibliography(items)
        else:
            self.doc.add_list(items, node.kind)

    def _labeled(self, node: Note | Example) -> Any:
        contents = [self.c.content(item, node.line) for item in node.items]
        if node.plural:
            return contents
        single = contents[0]
        # Библиотека отличает одиночное содержимое от списка пунктов по первому элементу (Span/tuple):
        # список, начинающийся с обычной строки, сошёл бы за пункты — оборачиваем её в Span без свойств.
        if isinstance(single, list) and isinstance(single[0], str):
            single = [Span(single[0]), *single[1:]]
        return single

    def note(self, node: Note) -> None:
        self.doc.add_note(self._labeled(node))

    def example(self, node: Example) -> None:
        self.doc.add_example(self._labeled(node))

    def code(self, node: Code) -> None:
        if node.caption is not None:
            self.doc.add_code_block(node.lines, caption=self.c.plain(node.caption, node.line))
        else:
            self.doc.add_code_block(node.lines)

    def toc(self, node: Toc) -> None:
        kwargs: dict[str, Any] = {}
        if node.levels is not None:
            kwargs["levels"] = node.levels
        if node.heading is not UNSET:
            kwargs["heading"] = node.heading
        if node.placeholder is not None:
            kwargs["placeholder"] = node.placeholder
        self.doc.add_toc(**kwargs)

    def pagebreak(self, node: PageBreak) -> None:
        self.doc.raw_doc.add_page_break()


def render_nodes(
    doc: Any,
    nodes: list[Node],
    *,
    base_dir: str | Path | None = None,
    objects: dict[str, Any] | None = None,
) -> None:
    """Вызвать ``doc.add_*`` для каждого узла по порядку документа."""
    renderer = _Renderer(doc, Path(base_dir) if base_dir is not None else Path(os.getcwd()), dict(objects or {}))
    for node in nodes:
        renderer.node(node)

