"""Узлы AST разметки GWML (контракт impl §3.3). Парсер ничего не знает о документе и конфиге.

Строчные узлы (``Inline``) позиций не хранят, кроме ``Ref`` (ошибка висячей ссылки указывает на неё).
Блочные узлы наследуют ``Node.line`` — номер строки начала блока. Часть узлов рендерится только в поздних
фазах, но описана здесь целиком.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Union

from ..enums import ListKind


class _Unset:
    """Маркер «аргумент не задан» (``<toc/>`` без ``heading`` -> заголовок по конфигу)."""

    _instance: "_Unset | None" = None

    def __new__(cls) -> "_Unset":
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self) -> str:
        return "UNSET"

    def __bool__(self) -> bool:
        return False


UNSET = _Unset()


@dataclass(frozen=True)
class ObjRef:
    """Ссылка ``@name`` на Python-объект из ``objects`` (с позицией для ошибок)."""

    name: str
    line: int
    col: int


# --- строчные узлы ---------------------------------------------------------------------------------


@dataclass
class Text:
    text: str


@dataclass
class Dash:
    """``--`` : ``em`` (` -- `) -> ``cfg.dash_char``, ``range`` (``1--5``) -> ``cfg.range_dash_char``. Фаза 3."""

    kind: str  # "em" | "range"


@dataclass
class Styled:
    """``<span>``, ``**``, ``*``, `` ` ``, ``<term>``, ``<sp>``, ``<sup>``, ``<sub>``."""

    children: list["Inline"]
    bold: bool | None = None
    italic: bool | None = None
    underline: bool | None = None
    caps: bool | None = None
    style: str | None = None
    sup: bool = False
    sub: bool = False
    font_name: str | None = None
    size_pt: float | None = None
    spaced: bool = False  # зарезервировано: разрядка задаётся стилем ``letter_spaced`` (<sp>)


@dataclass
class Footnote:
    children: list["Inline"]


@dataclass
class Ref:
    target: str
    line: int
    col: int
    source: str = field(default="", repr=False, compare=False)


Inline = Union[Text, Dash, Styled, Footnote, Ref]


# --- блочные узлы ----------------------------------------------------------------------------------


@dataclass(kw_only=True)
class Node:
    line: int
    source: str = field(default="", repr=False, compare=False)


@dataclass(kw_only=True)
class Heading(Node):
    level: int
    title: list[Inline]
    numbered: bool = True
    in_toc: bool = True
    number: str | None = None


@dataclass(kw_only=True)
class Paragraph(Node):
    """Обычный абзац и ``<p>``."""

    content: list[Inline]
    style: str | None = None
    align: str | None = None


@dataclass(kw_only=True)
class Point(Node):
    content: list[Inline]


@dataclass
class ListNode:
    """Пункт списка; ``kind`` — вид маркера самого пункта, ``children`` — вложенный уровень (свой вид)."""

    kind: ListKind
    content: list[Inline]
    children: list["ListNode"] = field(default_factory=list)
    line: int = 0


@dataclass(kw_only=True)
class ListBlock(Node):
    items: list[ListNode]
    bibliography: bool = False

    @property
    def kind(self) -> ListKind:
        return ListKind.BIBLIOGRAPHY if self.bibliography else self.items[0].kind


class Merge(Enum):
    """Маркеры слияния ячейки таблицы: ``<`` — с левой, ``^`` — с верхней."""

    LEFT = "<"
    UP = "^"


MERGE_LEFT = Merge.LEFT
MERGE_UP = Merge.UP


@dataclass
class Cell:
    content: list[Inline] | Merge
    line: int = 0
    col: int = 0


@dataclass(kw_only=True)
class Table(Node):
    id: str | None = None
    n: str | None = None
    no_number: bool = False  # n=none
    title: list[Inline] | None = None
    grid_header: list[list[Cell]] = field(default_factory=list)
    grid_body: list[list[Cell]] | None = None
    rows_obj: ObjRef | None = None
    widths: list[float | None] = field(default_factory=list)  # None — «*»
    aligns: list[str] | None = None
    continuation: str | None = None
    unit: str | None = None
    no_bottom_border: bool = False
    no_inner_h: bool = False
    split_after: int | None = None
    repeat: int | None = None
    spacer: bool | None = None
    notes: list[list[Inline]] = field(default_factory=list)
    number: str | None = None
    ncols: int = 0
    header_merges: list[tuple[int, int, int, int]] = field(default_factory=list)
    body_merges: list[tuple[int, int, int, int]] = field(default_factory=list)


@dataclass(kw_only=True)
class Figure(Node):
    id: str | None = None
    n: str | None = None
    no_number: bool = False
    src: str | ObjRef | None = None
    width_mm: float | None = None
    caption: list[Inline] = field(default_factory=list)
    legend: list[Inline] | None = None
    note: list[Inline] | None = None
    number: str | None = None


@dataclass(kw_only=True)
class Formula(Node):
    id: str | None = None
    n: str | None = None
    no_number: bool = False
    omml: ObjRef | None = None
    punct: str = ""
    where: list[tuple[list[Inline], str]] | None = None
    number: str | None = None


@dataclass(kw_only=True)
class Note(Node):
    """``<note>``: ``plural`` — список ``- …`` (нумерованные «Примечания»), иначе один абзац."""

    items: list[list[Inline]]
    plural: bool = False


@dataclass(kw_only=True)
class Example(Node):
    items: list[list[Inline]]
    plural: bool = False


@dataclass(kw_only=True)
class Code(Node):
    lines: list[str]
    caption: list[Inline] | None = None


@dataclass(kw_only=True)
class Appendix(Node):
    code: str | None = None
    status: str = ""
    title: list[Inline] = field(default_factory=list)
    id: str | None = None
    number: str | None = None


@dataclass(kw_only=True)
class Toc(Node):
    levels: str | None = None
    heading: Any = UNSET  # str | None | UNSET
    placeholder: str | None = None


@dataclass(kw_only=True)
class Callout(Node):
    title: str = ""
    width_mm: float | None = None
    paragraphs: list[list[Inline]] = field(default_factory=list)


@dataclass(kw_only=True)
class Call(Node):
    fn: ObjRef


@dataclass(kw_only=True)
class PageBreak(Node):
    pass


@dataclass(kw_only=True)
class Nir(Node):
    kind: str  # "title-page" | "executors" | "abstract" | "terms" | "abbreviations"
    data: ObjRef
    attrs: dict[str, Any] = field(default_factory=dict)


@dataclass(kw_only=True)
class Include(Node):
    path: str
