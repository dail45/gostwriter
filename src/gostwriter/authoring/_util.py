"""Общие внутренние помощники authoring: перевод значений конфига в python-docx и XML-хелперы."""

from __future__ import annotations

from typing import Any

from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from ..config.elements import CaptionSpec, Spacer
from ..config.primitives import BorderLine, DirectFormat, RunProps
from ..config.styles import TableFormat
from ..setup.xml_utils import set_table_borders, set_table_cell_margins


class _Unset:
    """Маркер «аргумент не передан» (когда ``None`` уже имеет смысл, например «без заголовка»)."""

    _instance: "_Unset | None" = None

    def __new__(cls) -> "_Unset":
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self) -> str:  # pragma: no cover - отладочный вывод
        return "UNSET"

    def __bool__(self) -> bool:
        return False


UNSET = _Unset()

ALIGN_MAP: dict[str, WD_ALIGN_PARAGRAPH] = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
JC_VALUES: dict[str, str] = {"left": "left", "center": "center", "right": "right", "justify": "both"}
TABLE_ALIGN_MAP: dict[str, WD_TABLE_ALIGNMENT] = {
    "left": WD_TABLE_ALIGNMENT.LEFT,
    "center": WD_TABLE_ALIGNMENT.CENTER,
    "right": WD_TABLE_ALIGNMENT.RIGHT,
}
VALIGN_MAP: dict[str, WD_ALIGN_VERTICAL] = {
    "top": WD_ALIGN_VERTICAL.TOP,
    "center": WD_ALIGN_VERTICAL.CENTER,
    "bottom": WD_ALIGN_VERTICAL.BOTTOM,
}


def to_wd_align(align: Any) -> WD_ALIGN_PARAGRAPH | None:
    """Строковое выравнивание конфига ("left"/"center"/"right"/"justify") -> ``WD_ALIGN_PARAGRAPH``."""
    if align is None or not isinstance(align, str):
        return align  # WD_ALIGN_PARAGRAPH / сырое значение python-docx передаём как есть (прежнее поведение)
    return ALIGN_MAP[align]


def format_kwargs(fmt: DirectFormat | None, **overrides: Any) -> dict[str, Any]:
    """Поля ``DirectFormat`` -> именованные аргументы ``add_text`` (``None`` не передаётся); ``overrides`` сильнее."""
    out: dict[str, Any] = {}
    if fmt is not None:
        for name in (
            "align",
            "space_before_pt",
            "space_after_pt",
            "first_line_cm",
            "left_indent_cm",
            "right_indent_cm",
            "line_spacing",
            "keep_with_next",
            "suppress_hyphens",
        ):
            value = getattr(fmt, name)
            if value is not None:
                out[name] = value
    out.update(overrides)
    return out


def border_tuple(line: BorderLine) -> tuple[str, int, str]:
    """``BorderLine`` -> кортеж ``(val, sz, color)`` для ``set_table_borders`` / ``set_cell_borders``."""
    return (line.style, line.size_eighths, line.color)


def apply_table_borders(tbl, fmt: TableFormat, *, inside_h: BorderLine | None = None, bottom: BorderLine | None = None) -> None:
    """Записать tblBorders из формата таблицы (``inside_h`` / ``bottom`` — подмена линии)."""
    b = fmt.borders
    set_table_borders(
        tbl,
        top=border_tuple(b.top),
        bottom=border_tuple(bottom if bottom is not None else b.bottom),
        left=border_tuple(b.left),
        right=border_tuple(b.right),
        insideH=border_tuple(inside_h if inside_h is not None else b.inside_h),
        insideV=border_tuple(b.inside_v),
    )


def apply_table_margins(tbl, fmt: TableFormat) -> None:
    """Записать tblCellMar из формата таблицы."""
    m = fmt.cell_margins
    set_table_cell_margins(tbl, top=m.top, bottom=m.bottom, left=m.left, right=m.right)


def apply_table_format(tbl, fmt: TableFormat, *, inside_h: BorderLine | None = None, bottom: BorderLine | None = None) -> None:
    """Выравнивание, макет, границы и поля ячеек таблицы по ``TableFormat`` (порядок записи как в прежнем коде)."""
    tbl.alignment = TABLE_ALIGN_MAP[fmt.align]
    tbl.autofit = fmt.layout != "fixed"
    apply_table_borders(tbl, fmt, inside_h=inside_h, bottom=bottom)
    apply_table_margins(tbl, fmt)


def apply_cell_valign(cell, fmt: TableFormat) -> None:
    """Вертикальное выравнивание ячейки по формату (``None`` — не задавать)."""
    if fmt.cell_valign is not None:
        cell.vertical_alignment = VALIGN_MAP[fmt.cell_valign]


def apply_run_props(run, props: RunProps) -> None:
    """Прямое форматирование run-а по ``RunProps`` (только bold / italic / all_caps / size / font; ``None`` — пропуск)."""
    if props.bold is not None:
        run.bold = props.bold
    if props.italic is not None:
        run.italic = props.italic
    if props.all_caps is not None:
        run.font.all_caps = props.all_caps
    if props.underline is not None:
        run.underline = props.underline
    if props.small_caps is not None:
        run.font.small_caps = props.small_caps
    if props.superscript is not None:
        run.font.superscript = props.superscript
    if props.font is not None:
        run.font.name = props.font
    if props.size_pt is not None:
        run.font.size = Pt(props.size_pt)


def caption_content(
    cap: CaptionSpec,
    *,
    dash: str,
    num: str,
    title: str | None,
    split_label: bool = False,
    title_if_empty: bool = False,
):
    """Содержимое подписи по ``CaptionSpec``.

    Метка отдельным run-ом: со стилем ``label_char_style`` (если задан) либо простой строкой при ``split_label``;
    иначе — одна строка ``label + остаток``.
    """
    has_title = (title is not None) if title_if_empty else bool(title)
    if has_title:
        rest = cap.after_label.format(num=num, dash=dash, title=title)
    else:
        rest = cap.after_label_no_title.format(num=num, dash=dash, title="")
    if cap.label_char_style is not None:
        from .text import Span

        return [Span(cap.label, style=cap.label_char_style), rest]
    if split_label:
        return [cap.label, rest]
    return f"{cap.label}{rest}"


def add_spacer(doc, spacer: Spacer | None) -> None:
    """Пустой абзац-разделитель по ``Spacer`` (``None`` — ничего не добавлять)."""
    if spacer is None:
        return
    from .text import add_text

    add_text(
        doc,
        "",
        style=spacer.style,
        space_before_pt=spacer.space_before_pt,
        space_after_pt=spacer.space_after_pt,
    )
