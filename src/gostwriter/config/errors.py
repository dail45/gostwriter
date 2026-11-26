"""Исключение конфигурации v2 с точечным путём к проблемному полю."""

from __future__ import annotations


class ConfigError(ValueError):
    """Ошибка данных конфигурации. ``path`` — точечный путь вида ``styles.paragraph.heading_1.base``."""

    def __init__(self, message: str, path: str = "") -> None:
        self.path = path
        self.message = message
        super().__init__(f"{path}: {message}" if path else message)


def join_path(parent: str, child: str | int) -> str:
    """Соединить сегменты пути: ``join_path("a.b", "c") -> "a.b.c"``; индексы пишутся как ``a[0]``."""
    if isinstance(child, int):
        return f"{parent}[{child}]"
    return f"{parent}.{child}" if parent else str(child)
