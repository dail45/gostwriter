"""Атрибуты тегов (impl §4.2): сканирование тега, разбор ``name=value``, схемы и типизированное приведение."""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from .ast import ObjRef
from .errors import MarkupError
from .source import SENTINEL_FULL_RE, SENTINEL_START, InterpMap, resolve_interps

_TAG_START = re.compile(r"(</?)([a-z][a-z0-9-]*)")
_ATTR_NAME = re.compile(r"[a-z][a-z0-9-]*")
_BARE = re.compile(r"[^\s\"']+")
_OBJ_NAME = re.compile(r"[^\W\d]\w*")
_ID = re.compile(r"[\w:.-]+")
_BOOL_TRUE = {"yes", "true"}
_BOOL_FALSE = {"no", "false"}


# --- схемы -----------------------------------------------------------------------------------------


@dataclass(frozen=True)
class A:
    """Описание атрибута: ``kind`` in str/float/int/bool/enum/obj/pathobj/id; ``pathobj`` — строка или @-объект."""

    kind: str
    required: bool = False
    choices: tuple[str, ...] = ()

    @staticmethod
    def enum(*choices: str, required: bool = False) -> "A":
        return A("enum", required, tuple(choices))


STR, FLOAT, INT, BOOL, OBJ, ID = A("str"), A("float"), A("int"), A("bool"), A("obj"), A("id")
ALIGNS = A.enum("left", "center", "right", "justify")
STATUSES = A.enum("обязательное", "рекомендуемое", "справочное", required=True)

_NIR = {"data": A("obj", True), "heading": STR, "in-toc": BOOL}

BLOCK_SCHEMAS: dict[str, dict[str, A]] = {
    "p": {"style": STR, "align": ALIGNS},
    "point": {},
    "sources": {},
    "note": {},
    "example": {},
    "code": {"caption": STR},
    "toc": {"levels": STR, "heading": STR, "placeholder": STR},
    "pagebreak": {},
    "table": {
        "id": ID, "n": STR, "title": STR, "widths": A("str", True), "align": STR, "continuation": STR,
        "unit": STR, "no-bottom-border": BOOL, "no-inner-h": BOOL, "split-after": INT, "repeat": INT,
        "spacer": BOOL, "rows": OBJ,
    },
    "notes": {},
    "figure": {"id": ID, "n": STR, "src": A("pathobj", True), "width": FLOAT},
    "legend": {},
    "formula": {"id": ID, "n": STR, "omml": A("obj", True), "punct": STR},
    "where": {},
    "appendix": {"id": ID, "code": STR, "status": STATUSES},
    "callout": {"title": A("str", True), "width": FLOAT},
    "call": {"fn": A("obj", True)},
    "include": {"src": STR},
    "title-page": {"data": A("obj", True)},
    "executors": dict(_NIR),
    "abstract": dict(_NIR),
    "terms": dict(_NIR),
    "abbreviations": dict(_NIR),
}

INLINE_SCHEMAS: dict[str, dict[str, A]] = {
    "sup": {},
    "sub": {},
    "term": {},
    "sp": {},
    "fn": {},
    "ref": {},
    "span": {
        "style": STR, "size": FLOAT, "font": STR, "bold": BOOL, "italic": BOOL, "underline": BOOL, "caps": BOOL,
    },
}

BLOCK_TAGS = frozenset(BLOCK_SCHEMAS)
INLINE_TAGS = frozenset(INLINE_SCHEMAS)
SELF_CLOSING_BLOCK = frozenset(
    {"toc", "pagebreak", "call", "formula", "include", "title-page", "executors", "abstract", "terms", "abbreviations"}
)
POSITIONAL_TAGS = frozenset({"ref", "include"})


# --- позиции ---------------------------------------------------------------------------------------


def locate(text: str, idx: int, line0: int, col0: int) -> tuple[int, int]:
    """Смещение ``idx`` в ``text`` (начало которого — ``line0:col0``) -> (строка, колонка), обе с 1."""
    n = text.count("\n", 0, idx)
    if n == 0:
        return line0, col0 + idx
    return line0 + n, idx - text.rfind("\n", 0, idx)


# --- сканирование тега -----------------------------------------------------------------------------


@dataclass(frozen=True)
class Tag:
    name: str
    closing: bool
    body: str          # текст между именем и ``>`` (без завершающего ``/`` у самозакрывающегося)
    body_start: int    # смещение body в исходном тексте
    self_closing: bool
    end: int           # смещение сразу после ``>``


def scan_tag(text: str, start: int) -> Tag | None:
    """Прочитать тег, начинающийся с ``<`` в ``text[start]``: он заканчивается на первом ``>`` вне кавычек.

    ``None`` — если после ``<`` нет имени тега или ``>`` не найден (незакрытый тег / кавычка).
    """
    m = _TAG_START.match(text, start)
    if m is None:
        return None
    quote = ""
    i = m.end()
    n = len(text)
    while i < n:
        ch = text[i]
        if quote:
            if ch == quote:
                quote = ""
        elif ch in "\"'":
            quote = ch
        elif ch == ">":
            body = text[m.end():i]
            closing = m.group(1) == "</"
            self_closing = False
            if not closing and body.endswith("/"):
                self_closing = True
                body = body[:-1]
            return Tag(m.group(2), closing, body, m.end(), self_closing, i + 1)
        i += 1
    return None


# --- разбор атрибутов ------------------------------------------------------------------------------


@dataclass
class ParsedAttrs:
    """Типизированные значения атрибутов тега (ключи — как в разметке, например ``no-inner-h``)."""

    values: dict[str, Any] = field(default_factory=dict)
    positions: dict[str, tuple[int, int]] = field(default_factory=dict)
    positional: str | None = None
    positional_pos: tuple[int, int] | None = None

    def get(self, name: str, default: Any = None) -> Any:
        return self.values.get(name, default)

    def __contains__(self, name: str) -> bool:
        return name in self.values

    def pos(self, name: str, default: tuple[int, int]) -> tuple[int, int]:
        return self.positions.get(name, default)


@dataclass
class _Raw:
    text: str
    quoted: bool
    start: int  # смещение начала значения (вместе с кавычкой)


def parse_attrs(
    tag: str,
    body: str,
    *,
    line: int,
    col: int,
    inline: bool = False,
    interps: InterpMap | None = None,
) -> ParsedAttrs:
    """Разобрать атрибуты тега ``tag``; ``body`` начинается в позиции ``line:col`` (может содержать переводы строк).

    Строго: неизвестный атрибут, дубль, неверный тип, пропущенный обязательный — ``MarkupError`` с колонкой.
    """
    schema = (INLINE_SCHEMAS if inline else BLOCK_SCHEMAS)[tag]
    result = ParsedAttrs()
    raws: dict[str, _Raw | None] = {}  # None — флаг без значения
    n = len(body)
    i = 0
    first = True

    def err(msg: str, idx: int) -> MarkupError:
        ln, cl = locate(body, idx, line, col)
        return MarkupError(msg, line=ln, col=cl)

    while True:
        while i < n and body[i].isspace():
            i += 1
        if i >= n:
            break
        start = i
        m = _ATTR_NAME.match(body, i)
        has_eq = m is not None and m.end() < n and body[m.end()] == "="
        if tag in POSITIONAL_TAGS and first and not has_eq:
            raw, i = _read_value(body, i, err)
            first = False
            result.positional = resolve_interps(raw.text, interps)
            result.positional_pos = locate(body, start, line, col)
            if i < n and not body[i].isspace():
                raise err("после значения ожидался пробел", i)
            continue
        first = False
        if interps and body[i] == SENTINEL_START:
            raise err("подстановка t-string в имени атрибута не допускается", i)
        if m is None:
            raise err("ожидалось имя атрибута", i)
        name = m.group(0)
        i = m.end()
        if name not in schema:
            allowed = ", ".join(sorted(schema)) or "атрибутов нет"
            raise err(f"неизвестный атрибут «{name}» у тега <{tag}> (допустимы: {allowed})", start)
        if name in raws:
            raise err(f"атрибут «{name}» указан дважды", start)
        result.positions[name] = locate(body, start, line, col)
        if has_eq:
            raw, i = _read_value(body, i + 1, err)
            raws[name] = raw
            # позиция значения (для ошибок типа) — колонка самого значения
            result.positions[name] = locate(body, raw.start, line, col)
        else:
            raws[name] = None
        if i < n and not body[i].isspace():
            raise err("после значения атрибута ожидался пробел", i)

    for name, opt_raw in raws.items():
        result.values[name] = _coerce(tag, name, schema[name], opt_raw, result.positions[name], interps)
    for name, spec in schema.items():
        if spec.required and name not in result.values:
            raise MarkupError(f"у тега <{tag}> обязателен атрибут «{name}»", line=line, col=col)
    return result


def _read_value(body: str, i: int, err: Callable[[str, int], MarkupError]) -> tuple[_Raw, int]:
    n = len(body)
    if i < n and body[i] in "\"'":
        q = body[i]
        end = body.find(q, i + 1)
        if end < 0:
            raise err("не закрыта кавычка в значении атрибута", i)
        return _Raw(body[i + 1:end], True, i), end + 1
    m = _BARE.match(body, i)
    if m is None:
        raise err("пустое значение атрибута", i)
    return _Raw(m.group(0), False, i), m.end()


_INLINE_ATTRS = frozenset({("table", "title"), ("code", "caption")})


def _coerce(
    tag: str,
    name: str,
    spec: A,
    raw: _Raw | None,
    pos: tuple[int, int],
    interps: InterpMap | None = None,
) -> Any:
    line, col = pos

    def bad(msg: str) -> MarkupError:
        return MarkupError(f"атрибут «{name}» тега <{tag}>: {msg}", line=line, col=col)

    if raw is None:  # флаг без значения
        if spec.kind == "bool":
            return True
        raise bad("требуется значение")

    text = raw.text
    if interps:
        sm = SENTINEL_FULL_RE.match(text)
        if sm is not None and spec.kind in ("obj", "pathobj"):
            return ObjRef(f"__t{sm.group(1)}", line, col)
        # Для inline-атрибутов (title у table / caption у code) сентинел сохраняется до parse_inline.
        if not (spec.kind == "str" and (tag, name) in _INLINE_ATTRS):
            text = resolve_interps(text, interps)

    if not (interps and raw.text.startswith(SENTINEL_START)) and text.startswith("@"):
        if spec.kind not in ("obj", "pathobj"):
            raise bad("ссылка на объект @имя здесь не допускается (литеральная «@» пишется как \\@)")
        ident = text[1:]
        if _OBJ_NAME.fullmatch(ident) is None:
            raise bad(f"некорректное имя объекта «{ident}»")
        return ObjRef(ident, line, col)
    if spec.kind == "obj":
        raise bad("ожидалась ссылка на объект вида @имя")
    text = text.replace("\\@", "@")

    kind = spec.kind
    if kind in ("str", "pathobj"):
        return text
    if kind == "bool":
        low = text.lower()
        if low in _BOOL_TRUE:
            return True
        if low in _BOOL_FALSE:
            return False
        raise bad(f"ожидалось yes/no/true/false, получено «{text}»")
    if kind == "float":
        try:
            return float(text.replace(",", "."))
        except ValueError:
            raise bad(f"ожидалось число, получено «{text}»") from None
    if kind == "int":
        try:
            return int(text)
        except ValueError:
            raise bad(f"ожидалось целое число, получено «{text}»") from None
    if kind == "enum":
        if text not in spec.choices:
            raise bad(f"допустимы значения {', '.join(spec.choices)}; получено «{text}»")
        return text
    if kind == "id":
        if _ID.fullmatch(text) is None:
            raise bad(f"некорректный id «{text}» (допустимы буквы, цифры, «:», «.», «-», «_»)")
        return text
    raise AssertionError(f"неизвестный тип атрибута: {kind}")  # pragma: no cover
