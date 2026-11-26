"""Подготовка исходного текста разметки: первая пустая строка, dedent, CRLF, табы в отступах, t-string (3.14+)."""

from __future__ import annotations

import re
import textwrap
from dataclasses import dataclass, field
from typing import Any

from .errors import DEFAULT_SOURCE, MarkupError

try:
    from string.templatelib import Template  # type: ignore[import-not-found]  # Python 3.14+ (PEP 750)
except ImportError:  # pragma: no cover
    Template = None  # type: ignore[assignment,misc]

_CODE_OPEN = re.compile(r"<code(?=[\s>/])")
_CODE_CLOSE = "</code>"

SENTINEL_START = "\ue000"
SENTINEL_END = "\ue001"
SENTINEL_RE = re.compile(r"\ue000(\d+)\ue001")
SENTINEL_FULL_RE = re.compile(r"^\ue000(\d+)\ue001$")

InterpEntry = tuple[Any, str | None, str]  # (value, conversion, format_spec)
InterpMap = dict[str, InterpEntry]


@dataclass
class Prepared:
    """Результат подготовки: нормализованный текст, объекты для ``@name`` и метка источника.

    ``first_line`` — номер строки исходной строки Python/файла, соответствующей первой строке ``text``
    (2, если ведущая пустая строка была отброшена): так номера в ошибках совпадают с текстом литерала.
    """

    text: str
    objects: dict[str, Any] = field(default_factory=dict)
    source: str = DEFAULT_SOURCE
    first_line: int = 1
    interps: InterpMap = field(default_factory=dict)


def format_interp(interps: InterpMap, key: str, *, source: str = DEFAULT_SOURCE) -> str:
    """Отформатировать интерполяцию t-string для текстового контекста с учётом ``conversion`` и ``format_spec``."""
    value, conv, spec = interps[key]
    if conv == "r":
        value = repr(value)
    elif conv == "s":
        value = str(value)
    elif conv == "a":
        value = ascii(value)
    try:
        return format(value, spec) if spec else str(value)
    except Exception as exc:
        raise MarkupError(f"ошибка форматирования подстановки t-string: {exc}", source=source) from exc


def resolve_interps(text: str, interps: InterpMap | None, *, source: str = DEFAULT_SOURCE) -> str:
    """Заменить все сентинелы t-string в ``text`` на их отформатированные строковые значения."""
    if not interps or SENTINEL_START not in text:
        return text
    return SENTINEL_RE.sub(lambda m: format_interp(interps, m.group(1), source=source), text)


def prepare(
    markup: Any,
    objects: dict[str, Any] | None = None,
    *,
    source: str = DEFAULT_SOURCE,
    start_line: int = 1,
) -> Prepared:
    """Привести ``markup`` к виду для разбора.

    Строка: ``\\r\\n``/``\\r`` -> ``\\n``; если первая строка пустая — отбрасывается; затем ``textwrap.dedent``.
    Таб в отступе строки — ошибка (иначе вложенность списков неоднозначна), кроме содержимого ``<code>``.
    На Python 3.14+ принимается ``string.templatelib.Template`` (t-string): интерполяции заменяются
    сентинелами ``\\ue000{N}\\ue001``, а значения складываются в ``objects['__t{N}']``.
    """
    objs = dict(objects or {})
    if isinstance(markup, str):
        text, first_line = _normalize_str(markup, source, start_line=start_line)
        return Prepared(text, objs, source, first_line)
    if Template is not None and isinstance(markup, Template):
        return _prepare_template(markup, objs, source, start_line=start_line)
    raise MarkupError(f"ожидалась строка разметки, получено: {type(markup).__name__}", source=source)


def _prepare_template(
    template: Any,
    objects: dict[str, Any],
    source: str,
    *,
    start_line: int = 1,
) -> Prepared:
    parts: list[str] = []
    interps: InterpMap = {}
    for idx, s in enumerate(template.strings):
        if SENTINEL_START in s or SENTINEL_END in s:
            raise MarkupError("в тексте разметки встретился зарезервированный символ", source=source)
        parts.append(s)
        if idx < len(template.interpolations):
            interp = template.interpolations[idx]
            key = str(idx)
            objects[f"__t{key}"] = interp.value
            interps[key] = (interp.value, interp.conversion, interp.format_spec)
            parts.append(f"{SENTINEL_START}{key}{SENTINEL_END}")
    text, first_line = _normalize_str("".join(parts), source, start_line=start_line)
    return Prepared(text, objects, source, first_line, interps)


def _normalize_str(markup: str, source: str, *, start_line: int = 1) -> tuple[str, int]:
    text = markup.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    first_line = start_line
    lines = text.split("\n")
    if lines and not lines[0].strip():
        lines = lines[1:]
        first_line += 1
    text = textwrap.dedent("\n".join(lines))
    _check_tabs(text, first_line, source)
    return text, first_line


def _check_tabs(text: str, first_line: int, source: str) -> None:
    in_code = False
    for i, line in enumerate(text.split("\n")):
        if in_code:
            if line.startswith(_CODE_CLOSE):
                in_code = False
            continue
        stripped = line.lstrip(" \t")
        indent = line[: len(line) - len(stripped)]
        if "\t" in indent and stripped:
            raise MarkupError(
                "табуляция в отступе: используйте пробелы",
                line=first_line + i,
                col=indent.index("\t") + 1,
                source=source,
            )
        if _CODE_OPEN.match(line) and _CODE_CLOSE not in line:
            in_code = True
