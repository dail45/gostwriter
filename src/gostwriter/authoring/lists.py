"""Высокоуровневый API вставки перечислений (поверх add_text и ParagraphStyle)."""

from __future__ import annotations

from typing import Sequence

from ..enums import ListKind, ParagraphStyle
from ..setup.numbering import AbstractNumId
from ._context import unwrap_doc
from .text import Span, TextContent, add_text


def _with_suffix(content: TextContent, suffix: str) -> TextContent:
    if not suffix:
        return content
    if isinstance(content, str):
        if content.endswith((";", ".", ",", ":", "!", "?")):
            return content
        return f"{content}{suffix}"
    if isinstance(content, Span):
        return [content, suffix]
    items = list(content)
    if not items:
        return suffix
    last = items[-1]
    if isinstance(last, str) and last.endswith((";", ".", ",", ":", "!", "?")):
        return items
    items.append(suffix)
    return items


# Точный 29-буквенный алфавит Word для ST_NumberFormat="russianLower"
# (ё, й, ъ, ь Word пропускает сам).
_WORD_RUSSIAN_LOWER = "абвгдежзиклмнопрстуфхцчшщыэюя"
_GOST_EXCLUDED_LETTERS = frozenset("ёйзочьыъ")
_GOST_MAX_LETTER_ITEMS = sum(
    1 for ch in _WORD_RUSSIAN_LOWER if ch not in _GOST_EXCLUDED_LETTERS
)  # 25


def _next_gost_letter_pos(word_pos: int) -> int:
    """Сдвигает 1-based позицию в russianLower вперёд, пока буква запрещена ГОСТ."""
    while word_pos <= len(_WORD_RUSSIAN_LOWER) and _WORD_RUSSIAN_LOWER[word_pos - 1] in _GOST_EXCLUDED_LETTERS:
        word_pos += 1
    return word_pos


def add_list(
    doc,
    items: Sequence[TextContent],
    kind: ListKind = ListKind.DASH,
    *,
    level: int = 0,
    auto_punctuate: bool = False,
    punct_separator: str = ";",
    punct_end: str = ".",
    strict_gost_letters: bool = True,
) -> list:
    """
    Вставить перечисление заданного типа ListKind на уровне level (ilvl=0, 1, 2...).

    Внутри для каждого элемента вызывается базовая функция add_text() с соответствующим
    стилем из ParagraphStyle, уровнем ilvl=level и перезапущенным num_id.
    """
    _raw_doc, _cfg, nh, _fn = unwrap_doc(doc)
    items_list = list(items)
    if not items_list:
        return []

    def _prepare_item(idx: int, raw_item: TextContent) -> TextContent:
        if not auto_punctuate:
            return raw_item
        is_last = idx == len(items_list) - 1
        return _with_suffix(raw_item, punct_end if is_last else punct_separator)

    if kind is ListKind.DASH:
        nid = nh.new_restarted_num(AbstractNumId.LIST_DASH, ilvl=level, start=1)
        return [
            add_text(
                doc,
                _prepare_item(i, item),
                style=ParagraphStyle.LIST_DASH,
                num_id=nid,
                ilvl=level,
            )
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.LETTER:
        if strict_gost_letters:
            if len(items_list) > _GOST_MAX_LETTER_ITEMS:
                # Более 25 пунктов: жёстко переключаем ВЕСЬ список на «1)»
                nid = nh.new_restarted_num(
                    AbstractNumId.LIST_DIGIT,
                    ilvl=level,
                    start=1,
                )
                return [
                    add_text(
                        doc,
                        _prepare_item(i, item),
                        style=ParagraphStyle.LIST_DIGIT,
                        num_id=nid,
                        ilvl=level,
                    )
                    for i, item in enumerate(items_list)
                ]

            # <= 25 пунктов: нативный russianLower с перескоком через startOverride
            # Точки сегментации (1-based): 1 (а–ж), 9 (и–н), 15 (п–ц), 24 (ш–щ), 27 (э–я)
            paragraphs = []
            word_pos = 0
            nid = None
            for i, item in enumerate(items_list):
                next_pos = _next_gost_letter_pos(word_pos + 1)
                if nid is None or next_pos != word_pos + 1:
                    nid = nh.new_restarted_num(
                        AbstractNumId.LIST_ALPHA,
                        ilvl=level,
                        start=next_pos,
                    )
                word_pos = next_pos
                paragraphs.append(
                    add_text(
                        doc,
                        _prepare_item(i, item),
                        style=ParagraphStyle.LIST_ALPHA,
                        num_id=nid,
                        ilvl=level,
                    )
                )
            return paragraphs

        # strict_gost_letters=False — прежнее поведение (один список без пропусков)
        nid = nh.new_restarted_num(AbstractNumId.LIST_ALPHA, ilvl=level, start=1)
        return [
            add_text(
                doc,
                _prepare_item(i, item),
                style=ParagraphStyle.LIST_ALPHA,
                num_id=nid,
                ilvl=level,
            )
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.DIGIT:
        nid = nh.new_restarted_num(AbstractNumId.LIST_DIGIT, ilvl=level, start=1)
        return [
            add_text(
                doc,
                _prepare_item(i, item),
                style=ParagraphStyle.LIST_DIGIT,
                num_id=nid,
                ilvl=level,
            )
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.BIBLIOGRAPHY:
        nid = nh.new_restarted_num(AbstractNumId.BIBLIOGRAPHY, ilvl=level, start=1)
        return [
            add_text(
                doc,
                item,
                style=ParagraphStyle.BIBLIOGRAPHY,
                num_id=nid,
                ilvl=level,
            )
            for item in items_list
        ]

    raise ValueError(f"Неподдерживаемый тип списка: {kind!r}")


def add_dash_list(
    doc,
    items: Sequence[TextContent],
    *,
    level: int = 0,
    auto_punctuate: bool = False,
) -> list:
    """Вставить маркированное перечисление с тире."""
    return add_list(doc, items, kind=ListKind.DASH, level=level, auto_punctuate=auto_punctuate)


def add_letter_list(
    doc,
    items: Sequence[TextContent],
    *,
    level: int = 0,
    auto_punctuate: bool = False,
    strict_gost_letters: bool = True,
) -> list:
    """Вставить буквенное перечисление а), б), в)..."""
    return add_list(
        doc,
        items,
        kind=ListKind.LETTER,
        level=level,
        auto_punctuate=auto_punctuate,
        strict_gost_letters=strict_gost_letters,
    )


def add_digit_list(
    doc,
    items: Sequence[TextContent],
    *,
    level: int = 0,
    auto_punctuate: bool = False,
) -> list:
    """Вставить цифровое перечисление 1), 2), 3)... (уровень level=0, 1, 2...)."""
    return add_list(doc, items, kind=ListKind.DIGIT, level=level, auto_punctuate=auto_punctuate)


def add_bibliography(
    doc,
    items: Sequence[TextContent],
    *,
    level: int = 0,
) -> list:
    """Вставить нумерованный список использованных источников (1., 2., 3.)."""
    return add_list(doc, items, kind=ListKind.BIBLIOGRAPHY, level=level)
