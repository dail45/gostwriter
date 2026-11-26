"""Фронтматтер ``+++ … +++`` для ``.gw``-файлов (impl §3, §7): разбор TOML v2 -> ``DocConfig``."""

from __future__ import annotations

import tomllib
from typing import Any

from ..config import ConfigError, DocConfig, load_config
from .errors import DEFAULT_SOURCE, MarkupError

_FENCE = "+++"


def _split_lines(text: str) -> list[str]:
    clean = text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    return clean.split("\n")


def has_frontmatter(text: str) -> bool:
    """Проверить, начинается ли текст с открывающего разделителя ``+++``."""
    lines = _split_lines(text)
    return bool(lines) and lines[0].rstrip() == _FENCE


def split_frontmatter(text: str, *, source: str = DEFAULT_SOURCE) -> tuple[DocConfig | None, str, int]:
    """Отделить блок ``+++ … +++`` в начале файла ``.gw``.

    Возвращает ``(cfg_or_none, body_text, body_first_line)``, где ``body_first_line`` — 1-базный номер
    первой строки ``body_text`` в исходном файле (чтобы номера строк в ошибках совпадали с файлом).
    """
    lines = _split_lines(text)
    if not lines or lines[0].rstrip() != _FENCE:
        return None, "\n".join(lines), 1

    close_idx: int | None = None
    for idx in range(1, len(lines)):
        if lines[idx].rstrip() == _FENCE:
            close_idx = idx
            break
    if close_idx is None:
        raise MarkupError("блок конфигурации +++ в начале файла не закрыт (нет +++)", line=1, col=1, source=source)

    toml_src = "\n".join(lines[1:close_idx])
    try:
        data: dict[str, Any] = tomllib.loads(toml_src)
    except tomllib.TOMLDecodeError as exc:
        lineno = getattr(exc, "lineno", None)
        colno = getattr(exc, "colno", None)
        err_line = (1 + lineno) if isinstance(lineno, int) else 2
        err_col = colno if isinstance(colno, int) else None
        raise MarkupError(f"ошибка TOML во фронтматтере: {exc}", line=err_line, col=err_col, source=source) from None

    try:
        cfg = load_config(data)
    except ConfigError as exc:
        raise MarkupError(f"ошибка конфигурации во фронтматтере: {exc}", line=2, col=1, source=source) from None

    body_lines = lines[close_idx + 1:]
    return cfg, "\n".join(body_lines), close_idx + 2
