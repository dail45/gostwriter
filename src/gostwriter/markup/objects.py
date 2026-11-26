"""Python-объекты ``@name`` (impl §6): картинки, строки таблицы, OMML, вызываемые.

``ObjectResolver`` живёт один вызов ``write()``: временный каталог для фигур существует, пока идёт рендер
(``add_figure`` читает файл сразу), и удаляется в ``close()``. matplotlib не импортируется: фигура — любой объект
с методом ``savefig``.
"""

from __future__ import annotations

import os
import tempfile
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any

from ..authoring.nir_elements import (
    ExecutorEntry,
    ExecutorGroup,
    NirAbstractData,
    NirTitlePageData,
)
from ..authoring.text import Span, TextContent
from .ast import ObjRef
from .errors import MarkupError

_IMAGE_HINT = "ожидалась картинка (путь, matplotlib Figure или функция)"


class ObjectResolver:
    def __init__(self, objects: dict[str, Any] | None = None, base_dir: str | Path | None = None) -> None:
        self.objects = dict(objects or {})
        self.base_dir = Path(base_dir) if base_dir is not None else Path(os.getcwd())
        self._tmp: tempfile.TemporaryDirectory[str] | None = None
        self._fig_count = 0

    def close(self) -> None:
        if self._tmp is not None:
            self._tmp.cleanup()
            self._tmp = None

    def __enter__(self) -> "ObjectResolver":
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    # --- общее ---

    def get(self, ref: ObjRef) -> Any:
        if ref.name not in self.objects:
            known = ", ".join(sorted(self.objects)) or "объекты не переданы"
            raise MarkupError(
                f"неизвестный объект @{ref.name} (передайте его именованным аргументом write(); доступны: {known})",
                line=ref.line,
                col=ref.col,
            )
        return self.objects[ref.name]

    def _type_error(self, ref: ObjRef, expected: str, value: Any) -> MarkupError:
        return MarkupError(
            f"@{ref.name}: {expected}, получено {type(value).__name__}", line=ref.line, col=ref.col
        )

    # --- картинки ---

    def image(self, src: str | ObjRef, *, line: int) -> Path:
        """Путь к существующему файлу рисунка: строка/Path, объект с ``savefig`` или функция ``f(path)``."""
        if isinstance(src, ObjRef):
            value = self.get(src)
            err_line, err_col = src.line, src.col
            label = f"@{src.name}"
        else:
            value, err_line, err_col, label = src, line, 1, None

        if isinstance(value, (str, os.PathLike)):
            path = Path(value)
            if not path.is_absolute():
                path = self.base_dir / path
            if not path.is_file():
                raise MarkupError(f"файл рисунка не найден: {path}", line=err_line, col=err_col)
            return path
        if hasattr(value, "savefig"):
            return self._render_to_png(label, err_line, err_col, lambda p: value.savefig(p))
        if callable(value):
            return self._render_to_png(label, err_line, err_col, value)
        assert isinstance(src, ObjRef)
        raise self._type_error(src, _IMAGE_HINT, value)

    def _render_to_png(self, label: str | None, err_line: int, err_col: int, draw: Callable[[str], Any]) -> Path:
        if self._tmp is None:
            self._tmp = tempfile.TemporaryDirectory(prefix="gwml_")
        self._fig_count += 1
        path = Path(self._tmp.name) / f"fig{self._fig_count}.png"
        try:
            draw(str(path))
        except MarkupError:
            raise
        except Exception as exc:  # ошибка пользовательского кода рисования
            raise MarkupError(
                f"{label or 'рисунок'}: ошибка при создании картинки: {exc}", line=err_line, col=err_col
            ) from exc
        if not path.is_file():
            raise MarkupError(
                f"{label or 'рисунок'}: функция не создала файл {path.name}", line=err_line, col=err_col
            )
        return path

    # --- строки таблицы ---

    def rows(self, ref: ObjRef, ncols: int) -> list[list[TextContent]]:
        """``Sequence[Sequence[TextContent | int | float]]`` -> строки с ячейками ``TextContent``."""
        value = self.get(ref)
        if isinstance(value, (str, bytes)) or not isinstance(value, Sequence):
            raise self._type_error(ref, "ожидался список строк (список списков ячеек)", value)
        out: list[list[TextContent]] = []
        for i, row in enumerate(value):
            if isinstance(row, (str, bytes)) or not isinstance(row, Sequence):
                raise MarkupError(
                    f"@{ref.name}[{i}]: строка должна быть списком ячеек, получено {type(row).__name__}",
                    line=ref.line,
                    col=ref.col,
                )
            if len(row) != ncols:
                raise MarkupError(
                    f"@{ref.name}[{i}]: в строке {len(row)} ячеек, а колонок в таблице: {ncols}",
                    line=ref.line,
                    col=ref.col,
                )
            out.append([self._cell(ref, i, j, cell) for j, cell in enumerate(row)])
        return out

    @staticmethod
    def _cell(ref: ObjRef, i: int, j: int, cell: Any) -> TextContent:
        if isinstance(cell, bool):
            raise MarkupError(f"@{ref.name}[{i}][{j}]: bool не поддерживается как ячейка", line=ref.line, col=ref.col)
        if isinstance(cell, (int, float)):
            return str(cell)
        if isinstance(cell, str):
            return cell
        if isinstance(cell, Span):
            return cell  # type: ignore[return-value]  # authoring/text.py:72 принимает одиночный Span
        if isinstance(cell, Sequence) and all(isinstance(s, (str, Span, tuple)) for s in cell):
            return list(cell)
        raise MarkupError(
            f"@{ref.name}[{i}][{j}]: ячейка должна быть строкой, числом или последовательностью Span, "
            f"получено {type(cell).__name__}",
            line=ref.line,
            col=ref.col,
        )

    # --- для фазы 4 ---

    def omml(self, ref: ObjRef) -> str:
        value = self.get(ref)
        if not isinstance(value, str):
            raise self._type_error(ref, "ожидалась строка OMML (результат omml_*)", value)
        return value

    def function(self, ref: ObjRef) -> Callable[..., Any]:
        value = self.get(ref)
        if not callable(value):
            raise self._type_error(ref, "ожидалась функция doc -> None", value)
        return value

    def nir_data(self, kind: str, ref: ObjRef) -> Any:
        value = self.get(ref)
        if kind == "title-page":
            if not isinstance(value, NirTitlePageData):
                raise self._type_error(ref, "ожидался объект NirTitlePageData", value)
            return value
        if kind == "abstract":
            if not isinstance(value, NirAbstractData):
                raise self._type_error(ref, "ожидался объект NirAbstractData", value)
            return value
        if kind == "executors":
            if isinstance(value, (str, bytes)) or not isinstance(value, Sequence):
                raise self._type_error(ref, "ожидался список ExecutorGroup или ExecutorEntry", value)
            items = list(value)
            for i, item in enumerate(items):
                if not isinstance(item, (ExecutorGroup, ExecutorEntry)):
                    raise MarkupError(
                        f"@{ref.name}[{i}]: ожидался ExecutorGroup или ExecutorEntry, получено {type(item).__name__}",
                        line=ref.line,
                        col=ref.col,
                    )
            return items
        if kind in ("terms", "abbreviations"):
            if isinstance(value, (str, bytes)) or not isinstance(value, Sequence):
                raise self._type_error(ref, "ожидался список пар (термин, определение)", value)
            pairs: list[tuple[str, str]] = []
            for i, item in enumerate(value):
                if (
                    isinstance(item, (str, bytes))
                    or not isinstance(item, Sequence)
                    or len(item) != 2
                    or not isinstance(item[0], str)
                    or not isinstance(item[1], str)
                ):
                    raise MarkupError(
                        f"@{ref.name}[{i}]: ожидалась пара строк (ключ, значение)",
                        line=ref.line,
                        col=ref.col,
                    )
                pairs.append((item[0], item[1]))
            return pairs
        raise AssertionError(f"неизвестный НИР-тег: {kind}")  # pragma: no cover
