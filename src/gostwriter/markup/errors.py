"""Исключение разметки GWML с позицией (строка, колонка) и меткой источника."""

from __future__ import annotations

DEFAULT_SOURCE = "<markup>"


class MarkupError(ValueError):
    """Ошибка разбора или рендера GWML. ``str(e)`` -> ``"report.gw:14:7: неизвестный тег <tabel>"``.

    ``line`` / ``col`` нумеруются с 1; любое из них может быть ``None`` (тогда опускается в тексте).
    ``source`` можно уточнить позже (разбор не знает имени файла): ``str()`` вычисляется при каждом вызове.
    """

    def __init__(
        self,
        message: str,
        *,
        line: int | None = None,
        col: int | None = None,
        source: str = DEFAULT_SOURCE,
    ) -> None:
        super().__init__(message)
        self.message = message
        self.line = line
        self.col = col
        self.source = source

    def __str__(self) -> str:
        pos = self.source
        if self.line is not None:
            pos += f":{self.line}"
            if self.col is not None:
                pos += f":{self.col}"
        return f"{pos}: {self.message}"
