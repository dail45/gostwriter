"""Таблицы GWML (impl §4.3): сетка ячеек, маркеры слияния ``<`` / ``^``, ``widths``, ``align``.

Чистая логика без документа и конфига, кроме ``resolve_widths`` (ей нужна ширина полосы набора).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from .ast import MERGE_LEFT, MERGE_UP, Cell, Merge
from .errors import MarkupError
from .inline import parse_inline
from .source import InterpMap

_SEPARATOR = re.compile(r"^={3,}$")
ALIGN_NAMES = {"l": "left", "c": "center", "r": "right", "j": "justify"}
WIDTH_TOLERANCE_MM = 0.5

MergeBox = tuple[int, int, int, int]  # (r1, c1, r2, c2), включительно


@dataclass
class Grid:
    header: list[list[Cell]]
    body: list[list[Cell]] | None  # None — разделителя === нет (вся сетка — шапка)
    ncols: int
    header_merges: list[MergeBox] = field(default_factory=list)
    body_merges: list[MergeBox] = field(default_factory=list)


def split_row(text: str) -> list[tuple[str, int]]:
    """Разделить строку по ``|`` (кроме ``\\|``); вернуть ``(текст ячейки без краевых пробелов, колонка начала)``."""
    cells: list[tuple[str, int]] = []
    start = 0
    i = 0
    n = len(text)
    while i <= n:
        if i == n or text[i] == "|":
            raw = text[start:i]
            lead = len(raw) - len(raw.lstrip())
            cells.append((raw.strip(), start + lead + 1))
            start = i + 1
        elif text[i] == "\\":
            i += 1  # пропустить экранированный символ
        i += 1
    return cells


def parse_grid(
    rows: list[tuple[int, str]],
    *,
    has_rows_obj: bool,
    tag_line: int,
    interps: InterpMap | None = None,
) -> Grid:
    """Разобрать строки сетки ``(номер строки, текст)`` в ``Grid``. Ошибки несут номер строки сетки."""
    for ln, text in rows:
        if not text.strip():
            raise MarkupError("пустая строка внутри таблицы", line=ln, col=1)
    seps = [k for k, (_ln, t) in enumerate(rows) if _SEPARATOR.match(t.strip())]
    if len(seps) > 1:
        raise MarkupError("разделитель шапки «===» допускается ровно один", line=rows[seps[1]][0], col=1)

    if seps:
        k = seps[0]
        head_rows, body_rows = rows[:k], rows[k + 1:]
        if not head_rows:
            raise MarkupError("шапка таблицы пуста: перед «===» нет строк", line=rows[k][0], col=1)
        if body_rows and has_rows_obj:
            raise MarkupError(
                "строки тела указаны и в разметке, и в rows=@…: оставьте один источник", line=body_rows[0][0], col=1
            )
        if not body_rows and not has_rows_obj:
            raise MarkupError("в таблице нет строк тела (после «===» пусто, rows=@… не задан)", line=rows[k][0], col=1)
    else:
        head_rows, body_rows = rows, []
        if not rows:
            raise MarkupError("таблица пуста", line=tag_line, col=1)
        if not has_rows_obj:
            raise MarkupError(
                "нет разделителя «===»: без него вся сетка — шапка, и тогда обязателен rows=@…", line=tag_line, col=1
            )

    split = [(ln, split_row(t)) for ln, t in head_rows + body_rows]
    ncols = len(split[0][1])
    for ln, cells in split:
        if len(cells) != ncols:
            raise MarkupError(f"в строке {len(cells)} колонок, ожидалось {ncols} (как в первой строке)", line=ln, col=1)

    def build(chunk: list[tuple[int, list[tuple[str, int]]]]) -> list[list[Cell]]:
        out = []
        for ln, cells in chunk:
            row = []
            for text, col in cells:
                if text == "<":
                    row.append(Cell(MERGE_LEFT, ln, col))
                elif text == "^":
                    row.append(Cell(MERGE_UP, ln, col))
                else:
                    row.append(Cell(parse_inline(text, "rich", line=ln, col=col, interps=interps) if text else [], ln, col))
            out.append(row)
        return out

    header = build(split[: len(head_rows)])
    body = build(split[len(head_rows):]) if seps else None
    grid = Grid(header, body, ncols)
    grid.header_merges = resolve_merges(header, "шапки")
    if body:
        grid.body_merges = resolve_merges(body, "тела")
    return grid


def resolve_merges(section: list[list[Cell]], where: str = "таблицы") -> list[MergeBox]:
    """Маркеры ``<`` / ``^`` -> прямоугольники слияния, в порядке строк по левому верхнему углу.

    Каждая область — якорь (обычная ячейка) плюс маркеры; обязана быть прямоугольником. Слияние между шапкой и
    телом невозможно: секции разбираются независимо, а ``^`` в первой строке секции — ошибка.
    """
    anchors: dict[tuple[int, int], tuple[int, int]] = {}
    for r, row in enumerate(section):
        for c, cell in enumerate(row):
            if cell.content is MERGE_LEFT:
                if c == 0:
                    raise MarkupError("«<» в первой колонке: слева нет ячейки для объединения", line=cell.line, col=cell.col)
                anchors[(r, c)] = anchors[(r, c - 1)]
            elif cell.content is MERGE_UP:
                if r == 0:
                    raise MarkupError(
                        f"«^» в первой строке {where}: сверху нет ячейки (слияние шапки с телом невозможно)",
                        line=cell.line,
                        col=cell.col,
                    )
                anchors[(r, c)] = anchors[(r - 1, c)]
            else:
                anchors[(r, c)] = (r, c)

    groups: dict[tuple[int, int], list[tuple[int, int]]] = {}
    for pos, anchor in anchors.items():
        groups.setdefault(anchor, []).append(pos)

    boxes: list[MergeBox] = []
    for anchor in sorted(groups):
        members = groups[anchor]
        if len(members) == 1:
            continue
        r1, c1 = anchor
        r2 = max(r for r, _c in members)
        c2 = max(c for _r, c in members)
        if (r2 - r1 + 1) * (c2 - c1 + 1) != len(members):
            bad = section[r2][c2]
            raise MarkupError(
                f"объединённая область ячейки в строке {where}, колонке {c1 + 1} не образует прямоугольник "
                f"(проверьте маркеры «<» и «^»)",
                line=bad.line,
                col=bad.col,
            )
        boxes.append((r1, c1, r2, c2))
    return boxes


# --- widths / align --------------------------------------------------------------------------------


def parse_widths(text: str, ncols: int, line: int, col: int = 1) -> list[float | None]:
    """``"65 25 *"`` -> ``[65.0, 25.0, None]`` (``None`` — «*»). Число значений обязано быть равно числу колонок."""
    out: list[float | None] = []
    for tok in text.split():
        if tok == "*":
            if None in out:
                raise MarkupError("в widths допускается не более одного «*»", line=line, col=col)
            out.append(None)
            continue
        try:
            value = float(tok.replace(",", "."))
        except ValueError:
            raise MarkupError(f"widths: «{tok}» — не число и не «*»", line=line, col=col) from None
        if value <= 0:
            raise MarkupError(f"widths: ширина должна быть положительной, получено «{tok}»", line=line, col=col)
        out.append(value)
    if len(out) != ncols:
        raise MarkupError(f"widths: {len(out)} значений, а в таблице колонок: {ncols}", line=line, col=col)
    return out


def resolve_widths(widths: list[float | None], body_width_mm: float, line: int) -> list[float]:
    """Подставить «*» = ширина полосы − сумма остальных; проверить, что итог помещается в полосу набора."""
    fixed = sum(w for w in widths if w is not None)
    result: list[float] = []
    for w in widths:
        if w is None:
            star = body_width_mm - fixed
            if star <= 0:
                raise MarkupError(
                    f"widths: на «*» не осталось места: сумма остальных {fixed:g} мм ≥ ширины полосы {body_width_mm:g} мм",
                    line=line,
                    col=1,
                )
            result.append(star)
        else:
            result.append(w)
    total = sum(result)
    if total > body_width_mm + WIDTH_TOLERANCE_MM:
        raise MarkupError(
            f"widths: сумма ширин {total:g} мм больше ширины полосы набора {body_width_mm:g} мм", line=line, col=1
        )
    return result


def parse_aligns(text: str, ncols: int, line: int, col: int = 1) -> list[str]:
    """``"l c r j"`` -> ``["left", "center", "right", "justify"]``; по одному значению на колонку."""
    out = []
    for tok in text.split():
        if tok not in ALIGN_NAMES:
            raise MarkupError(f"align: допустимы l, c, r, j; получено «{tok}»", line=line, col=col)
        out.append(ALIGN_NAMES[tok])
    if len(out) != ncols:
        raise MarkupError(f"align: {len(out)} значений, а в таблице колонок: {ncols}", line=line, col=col)
    return out


__all__ = [
    "Grid",
    "Merge",
    "MergeBox",
    "parse_aligns",
    "parse_grid",
    "parse_widths",
    "resolve_merges",
    "resolve_widths",
    "split_row",
]
