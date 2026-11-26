"""Подготовка исходного текста разметки: первая пустая строка, dedent, CRLF, табы в отступах."""

from __future__ import annotations

import re
import textwrap
from dataclasses import dataclass, field
from typing import Any

from .errors import DEFAULT_SOURCE, MarkupError

_CODE_OPEN = re.compile(r"<code(?=[\s>/])")
_CODE_CLOSE = "</code>"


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


def prepare(markup: Any, objects: dict[str, Any] | None = None, *, source: str = DEFAULT_SOURCE) -> Prepared:
    """Привести ``markup`` к виду для разбора.

    Строка: ``\r\n``/``\r`` -> ``\n``; если первая строка пустая — отбрасывается; затем ``textwrap.dedent``.
    Таб в отступе строки — ошибка (иначе вложенность списков неоднозначна), кроме содержимого ``<code>``.
    Не-строка (шаблон t-string, PEP 750) — точка расширения фазы 4: сейчас ``MarkupError``.
    """
    objs = dict(objects or {})
    if isinstance(markup, str):
        text, first_line = _normalize_str(markup, source)
        return Prepared(text, objs, source, first_line)
    if hasattr(markup, "strings") and hasattr(markup, "interpolations"):
        return _prepare_template(markup, objs, source)
    raise MarkupError(f"ожидалась строка разметки, получено: {type(markup).__name__}", source=source)


def _prepare_template(template: Any, objects: dict[str, Any], source: str) -> Prepared:
    """Фаза 4: интерполяции -> сентинелы ``{N}`` + ``objects['__tN']``; здесь пока не поддерживается."""
    raise MarkupError("шаблонные строки (t-string) пока не поддерживаются", source=source)


def _normalize_str(markup: str, source: str) -> tuple[str, int]:
    text = markup.replace("\r\n", "\n").replace("\r", "\n")
    first_line = 1
    lines = text.split("\n")
    if lines and not lines[0].strip():
        lines = lines[1:]
        first_line = 2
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
