"""Высокоуровневый API вставки перечислений (поверх add_text и ParagraphStyle)."""

from __future__ import annotations

from typing import Sequence

from ..enums import GOST_RU_LETTERS_LOWER, ListKind, ParagraphStyle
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


def _prepend_prefix(content: TextContent, prefix: str) -> TextContent:
    if isinstance(content, str):
        return f"{prefix}{content}"
    if isinstance(content, Span):
        return [prefix, content]
    return [prefix, *content]


def add_list(
    doc,
    items: Sequence[TextContent],
    kind: ListKind = ListKind.DASH,
    *,
    auto_punctuate: bool = False,
    punct_separator: str = ";",
    punct_end: str = ".",
    strict_gost_letters: bool = True,
) -> list:
    """
    Вставить перечисление заданного типа ListKind.

    Внутри для каждого элемента вызывается базовая функция add_text() с соответствующим
    стилем из ParagraphStyle и (при необходимости) перезапущенным num_id.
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
        return [
            add_text(doc, _prepare_item(i, item), style=ParagraphStyle.LIST_DASH)
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.LETTER:
        # По п. 6.4.6 ГОСТ 7.32-2017 исключены буквы ё, з, й, о, ч, ъ, ы, ь.
        # Встроенный russianLower в Word на 8-й позиции выводит «з)».
        # Поэтому при >7 элементах и strict_gost_letters=True выводим точные буквы ГОСТ явно.
        if strict_gost_letters and len(items_list) > 7:
            if len(items_list) > len(GOST_RU_LETTERS_LOWER):
                raise ValueError(
                    f"Слишком много элементов ({len(items_list)}) для буквенного списка ГОСТ "
                    f"(максимум {len(GOST_RU_LETTERS_LOWER)} допустимых букв)."
                )
            return [
                add_text(
                    doc,
                    _prepend_prefix(_prepare_item(i, item), f"{GOST_RU_LETTERS_LOWER[i]}) "),
                    style=ParagraphStyle.LIST_ALPHA,
                    num_id=0,
                )
                for i, item in enumerate(items_list)
            ]

        nid = nh.new_restarted_num(AbstractNumId.LIST_ALPHA, ilvl=0, start=1)
        return [
            add_text(doc, _prepare_item(i, item), style=ParagraphStyle.LIST_ALPHA, num_id=nid)
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.DIGIT:
        nid = nh.new_restarted_num(AbstractNumId.LIST_DIGIT, ilvl=0, start=1)
        return [
            add_text(doc, _prepare_item(i, item), style=ParagraphStyle.LIST_DIGIT, num_id=nid)
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.DIGIT_NESTED:
        nid = nh.new_restarted_num(AbstractNumId.LIST_DIGIT_NESTED, ilvl=0, start=1)
        return [
            add_text(doc, _prepare_item(i, item), style=ParagraphStyle.LIST_DIGIT_NESTED, num_id=nid)
            for i, item in enumerate(items_list)
        ]

    if kind is ListKind.BIBLIOGRAPHY:
        nid = nh.new_restarted_num(AbstractNumId.BIBLIOGRAPHY, ilvl=0, start=1)
        return [
            add_text(doc, item, style=ParagraphStyle.BIBLIOGRAPHY, num_id=nid)
            for item in items_list
        ]

    raise ValueError(f"Неподдерживаемый тип списка: {kind!r}")


def add_dash_list(doc, items: Sequence[TextContent], *, auto_punctuate: bool = False) -> list:
    """Вставить маркированное перечисление с тире (1-й уровень, отступ 1.25 см)."""
    return add_list(doc, items, kind=ListKind.DASH, auto_punctuate=auto_punctuate)


def add_letter_list(
    doc,
    items: Sequence[TextContent],
    *,
    auto_punctuate: bool = False,
    strict_gost_letters: bool = True,
) -> list:
    """Вставить буквенное перечисление а), б), в)... (1-й уровень, отступ 1.25 см)."""
    return add_list(
        doc,
        items,
        kind=ListKind.LETTER,
        auto_punctuate=auto_punctuate,
        strict_gost_letters=strict_gost_letters,
    )


def add_digit_list(doc, items: Sequence[TextContent], *, auto_punctuate: bool = False) -> list:
    """Вставить обычное цифровое перечисление 1), 2), 3)... (1-й уровень, отступ 1.25 см)."""
    return add_list(doc, items, kind=ListKind.DIGIT, auto_punctuate=auto_punctuate)


def add_nested_digit_list(doc, items: Sequence[TextContent], *, auto_punctuate: bool = False) -> list:
    """Вставить вложенное цифровое перечисление 1), 2), 3)... (2-й уровень, отступ 1.75 см)."""
    return add_list(doc, items, kind=ListKind.DIGIT_NESTED, auto_punctuate=auto_punctuate)


def add_bibliography(doc, items: Sequence[TextContent]) -> list:
    """Вставить нумерованный список использованных источников (1., 2., 3.)."""
    return add_list(doc, items, kind=ListKind.BIBLIOGRAPHY)
