"""AST -> вызовы ``doc.add_*`` (impl §6). Своей вёрстки нет: только публичный API ``GostDocument``.

Фаза 1: абзацы, ``<p>``, заголовки, ``<point>``, списки, ``<sources>``, ``<note>``, ``<example>``, ``<code>``,
``<toc/>``, ``<pagebreak/>``. Строчная разметка сводится к простейшему эквивалентному ``TextContent``:
один run без свойств -> ``str``, иначе список ``str`` / ``Span``.
"""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import Any

from ..authoring.lists import ListItem
from ..authoring.nir_elements import (
    add_executors_list,
    add_nir_abbreviations,
    add_nir_abstract,
    add_nir_terms,
    add_nir_title_page,
)
from ..authoring.text import Span, TextContent, add_rich_runs
from ..setup.styles import resolve_paragraph_style
from .ast import (
    UNSET,
    Appendix,
    Call,
    Callout,
    Cell,
    Code,
    Dash,
    Example,
    Figure,
    Footnote,
    Formula,
    Heading,
    Inline,
    ListBlock,
    ListNode,
    Merge,
    Nir,
    Node,
    Note,
    PageBreak,
    Paragraph,
    Point,
    Ref,
    Styled,
    Table,
    Text,
    Toc,
)
from .errors import DEFAULT_SOURCE, MarkupError
from .numbering import MarkupState, resolve_ref
from .objects import ObjectResolver
from .tables import resolve_widths

_PROP_FIELDS = ("bold", "italic", "underline", "size_pt", "font_name")


class _Content:
    """Свёртка ``list[Inline]`` в ``TextContent`` / ``str`` с учётом конфига (тире, свойства Span)."""

    def __init__(self, cfg: Any, ids: dict[str, tuple[str, str | None]] | None = None) -> None:
        self.cfg = cfg
        self.ids = ids if ids is not None else {}
        markup = getattr(cfg.elements, "markup", None)
        self.typographic = getattr(markup, "typographic_dash", True)
        self._allow_fn = False

    def dash(self, kind: str) -> str:
        if not self.typographic:
            return "--"
        return self.cfg.dash_char if kind == "em" else self.cfg.range_dash_char

    def segments(self, inlines: list[Inline], line: int) -> list[tuple[str, dict[str, Any]]]:
        out: list[Any] = []
        self._allow_fn = False
        self._walk(inlines, {}, out, line)
        return out

    def ref_text(self, ref: Ref) -> str:
        return resolve_ref(ref, self.ids)

    def _walk(self, inlines: list[Inline], props: dict[str, Any], out: list, line: int) -> None:
        for node in inlines:
            if isinstance(node, Text):
                self._emit(out, node.text, props)
            elif isinstance(node, Dash):
                self._emit(out, self.dash(node.kind), props)
            elif isinstance(node, Styled):
                self._walk(node.children, self._merge(props, node, line), out, line)
            elif isinstance(node, Ref):
                self._emit(out, self.ref_text(node), props)
            elif isinstance(node, Footnote):
                if not self._allow_fn:
                    raise MarkupError("сноска <fn> здесь не допускается", line=line)
                out.append(node)
            else:  # pragma: no cover
                raise MarkupError(f"неизвестный строчный узел {type(node).__name__}", line=line)

    @staticmethod
    def _emit(out: list, text: str, props: dict[str, Any]) -> None:
        if not text:
            return
        if out and isinstance(out[-1], tuple) and out[-1][1] == props:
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

    @staticmethod
    def _to_content(segs: list[tuple[str, dict[str, Any]]]) -> TextContent:
        if not segs:
            return ""
        if len(segs) == 1 and not segs[0][1]:
            return segs[0][0]
        return [text if not props else Span(text, **props) for text, props in segs]

    def content(self, inlines: list[Inline], line: int) -> TextContent:
        return self._to_content(self.segments(inlines, line))

    def content_with_notes(self, inlines: list[Inline], line: int) -> list[TextContent | Footnote]:
        """Содержимое абзаца, разрезанное по сноскам: ``[текст, сноска, текст, ..., текст]`` (текст может быть "")."""
        out: list[Any] = []
        self._allow_fn = True
        try:
            self._walk(inlines, {}, out, line)
        finally:
            self._allow_fn = False
        parts: list[TextContent | Footnote] = []
        cur: list[tuple[str, dict[str, Any]]] = []
        for item in out:
            if isinstance(item, Footnote):
                parts.append(self._to_content(cur))
                parts.append(item)
                cur = []
            else:
                cur.append(item)
        parts.append(self._to_content(cur))
        return parts

    def footnote_text(self, fn: Footnote, line: int) -> str:
        """Плоский текст сноски: допустимы только текст, тире и ссылки (контракт: ничего, кроме Text/Dash/Ref)."""
        for child in fn.children:
            if not isinstance(child, (Text, Dash, Ref)):
                raise MarkupError("внутри <fn> допустим только текст и <ref/>", line=line)
        text = self.plain(fn.children, line)
        if not text.strip():
            raise MarkupError("пустая сноска <fn></fn>", line=line)
        return text

    def plain(self, inlines: list[Inline], line: int) -> str:
        return "".join(text for text, _props in self.segments(inlines, line))


def _as_single_note(content: TextContent) -> TextContent:
    """Библиотека отличает одиночное содержимое Примечания от списка пунктов по первому элементу (Span/tuple):
    список, начинающийся с обычной строки, сошёл бы за пункты — оборачиваем её в Span без свойств."""
    if isinstance(content, list) and isinstance(content[0], str):
        return [Span(content[0]), *content[1:]]
    return content


class _Renderer:
    def __init__(self, doc: Any, resolver: ObjectResolver, state: MarkupState) -> None:
        self.doc = doc
        self.cfg = doc.config
        self.objects = resolver
        self.c = _Content(self.cfg, state.ids)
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
            Table: self.table,
            Figure: self.figure,
            Formula: self.formula,
            Appendix: self.appendix,
            Callout: self.callout,
            Call: self.call,
            Nir: self.nir,
        }

    def node(self, node: Node) -> None:
        self.line = node.line
        handler = self._dispatch.get(type(node))
        if handler is None:
            raise MarkupError(
                f"узел {type(node).__name__} пока не поддерживается рендером",
                line=node.line,
                source=node.source or DEFAULT_SOURCE,
            )
        try:
            handler(node)
        except MarkupError as err:
            if err.source == DEFAULT_SOURCE and node.source:
                err.source = node.source
            raise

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
        if node.style is not None:
            kwargs["style"] = node.style
        self._text_with_notes(node.content, node.line, kwargs)

    def point(self, node: Point) -> None:
        parts = self.c.content_with_notes(node.content, node.line)
        if len(parts) == 1:
            self.doc.add_point(parts[0])
        else:
            self._add_with_notes(parts, node.line, {"style": self.cfg.elements.headings.point})

    def _text_with_notes(self, inlines: list[Inline], line: int, kwargs: dict[str, Any]) -> None:
        parts = self.c.content_with_notes(inlines, line)
        if len(parts) == 1:
            self.doc.add_text(parts[0], **kwargs)
        else:
            self._add_with_notes(parts, line, kwargs)

    def _add_with_notes(self, parts: list[Any], line: int, kwargs: dict[str, Any]) -> None:
        """Абзац со сносками: текст до первой сноски -> ``add_text``; затем для каждой сноски ``add_footnote``
        (знак встаёт в конец уже набранного текста) и остаток текста через ``add_rich_runs`` (те же run-ы, что у
        ``add_text``)."""
        p = self.doc.add_text(parts[0], **kwargs)
        for k in range(1, len(parts), 2):
            self.doc.add_footnote(p, self.c.footnote_text(parts[k], line))
            following = parts[k + 1]
            if following:
                add_rich_runs(p, following)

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
        return _as_single_note(contents[0])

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

    # --- таблицы и рисунки ---

    @staticmethod
    def _number(node: Table | Figure | Formula) -> str | None:
        """Номер объекта: вычисленный ``number`` (фаза 3) либо явный ``n``; ``n=none`` -> ``None``."""
        if node.no_number:
            return None
        return node.number if node.number is not None else node.n

    def _cell(self, cell: Cell) -> TextContent:
        if isinstance(cell.content, Merge):
            return ""
        return self.c.content(cell.content, cell.line)

    def table(self, node: Table) -> None:
        headers = [[self._cell(c) for c in row] for row in node.grid_header]
        if node.rows_obj is not None:
            rows = self.objects.rows(node.rows_obj, node.ncols)
        else:
            rows = [[self._cell(c) for c in row] for row in (node.grid_body or [])]
        widths = resolve_widths(node.widths, self.cfg.body_width_mm, node.line)

        number = self._number(node)
        kwargs: dict[str, Any] = {}
        if node.title is not None:
            if number is None:
                raise MarkupError(
                    "у таблицы есть title, но нет номера (n=none): название выводится только вместе с номером",
                    line=node.line,
                )
            kwargs["caption_title"] = self.c.plain(node.title, node.line)
        if number is not None:
            kwargs["caption_num"] = number
        if node.continuation is not None:
            kwargs["continuation_label"] = node.continuation
        if node.unit is not None:
            kwargs["unit_right"] = node.unit
        if node.header_merges:
            kwargs["header_merges"] = list(node.header_merges)
        if node.aligns is not None:
            kwargs["col_aligns"] = node.aligns
        if node.no_bottom_border:
            kwargs["no_bottom_border"] = True
        if node.no_inner_h:
            kwargs["no_inner_h"] = True
        if node.split_after is not None:
            kwargs["double_split_after_col"] = node.split_after
        if node.repeat is not None:
            kwargs["header_rows_count"] = node.repeat
        if node.spacer is not None:
            kwargs["add_trailing_spacer"] = node.spacer
        if node.notes:
            kwargs["footer_notes"] = [self.c.content(n, node.line) for n in node.notes]

        tbl = self.doc.add_table(headers, rows, widths, **kwargs)
        # Слияния тела: строки тела в таблице начинаются с индекса len(headers) (подпись/ед. изм. — абзацы
        # до таблицы, примечания — строка после тела), поэтому сдвиг = число строк шапки.
        shift = len(headers)
        for r1, c1, r2, c2 in node.body_merges:
            merged = tbl.cell(shift + r1, c1).merge(tbl.cell(shift + r2, c2))
            # python-docx переносит абзацы поглощённых ячеек (у них есть пустой run) — оставляем один абзац,
            # как делает add_table для слияний шапки.
            for extra in list(merged.paragraphs[1:]):
                extra._element.getparent().remove(extra._element)

    def figure(self, node: Figure) -> None:
        assert node.src is not None
        path = self.objects.image(node.src, line=node.line)
        kwargs: dict[str, Any] = {}
        number = self._number(node)
        if number is not None:
            kwargs["number"] = number
        if node.width_mm is not None:
            kwargs["width_mm"] = node.width_mm
        if node.legend is not None:
            kwargs["legend_runs"] = self.c.content(node.legend, node.line)
        if node.note is not None:
            kwargs["note_text"] = _as_single_note(self.c.content(node.note, node.line))
        self.doc.add_figure(path, self.c.content(node.caption, node.line), **kwargs)

    # --- формулы, приложения, выноски, call, НИР ---

    def formula(self, node: Formula) -> None:
        assert node.omml is not None
        omml = self.objects.omml(node.omml)
        kwargs: dict[str, Any] = {}
        number = self._number(node)
        if number is not None:
            kwargs["number_str"] = number
        if node.punct:
            kwargs["punct"] = node.punct
        if node.where is not None:
            kwargs["explication"] = [(self.c.content(sym, node.line), desc) for sym, desc in node.where]
        self.doc.add_formula(omml, **kwargs)

    def appendix(self, node: Appendix) -> None:
        code = node.number if node.number is not None else (node.code or "А")
        title = self.c.plain(node.title, node.line)
        self.doc.add_appendix_heading(code, node.status, title)

    def callout(self, node: Callout) -> None:
        style_key = self.cfg.elements.callout.title_style
        rendered_paras = [self.c.content(para, node.line) for para in node.paragraphs]

        def _build(cell: Any, raw_doc: Any) -> None:
            style = resolve_paragraph_style(raw_doc, style_key, self.cfg)
            for content in rendered_paras:
                p = cell.add_paragraph(style=style)
                add_rich_runs(p, content)

        kwargs: dict[str, Any] = {}
        if node.width_mm is not None:
            kwargs["width_mm"] = node.width_mm
        self.doc.add_callout_box(node.title, _build, **kwargs)

    def call(self, node: Call) -> None:
        fn = self.objects.function(node.fn)
        try:
            fn(self.doc)
        except MarkupError:
            raise
        except Exception as exc:
            raise MarkupError(
                f"@{node.fn.name}: ошибка при выполнении функции: {exc}",
                line=node.fn.line,
                col=node.fn.col,
            ) from exc

    def nir(self, node: Nir) -> None:
        data = self.objects.nir_data(node.kind, node.data)
        kwargs = dict(node.attrs)
        if node.kind == "title-page":
            add_nir_title_page(self.doc, data)
        elif node.kind == "executors":
            add_executors_list(self.doc, data, **kwargs)
        elif node.kind == "abstract":
            add_nir_abstract(self.doc, data, **kwargs)
        elif node.kind == "terms":
            add_nir_terms(self.doc, data, **kwargs)
        elif node.kind == "abbreviations":
            add_nir_abbreviations(self.doc, data, **kwargs)


def render_nodes(
    doc: Any,
    nodes: list[Node],
    *,
    base_dir: str | Path | None = None,
    objects: dict[str, Any] | None = None,
    state: MarkupState | None = None,
) -> None:
    """Вызвать ``doc.add_*`` для каждого узла по порядку документа (``state`` — id -> номер для ``<ref/>``)."""
    with ObjectResolver(objects, base_dir) as resolver:
        renderer = _Renderer(doc, resolver, state if state is not None else MarkupState())
        for node in nodes:
            renderer.node(node)

