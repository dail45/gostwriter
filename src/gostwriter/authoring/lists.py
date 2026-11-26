"""Высокоуровневый API вставки перечислений (поверх add_text и стилей конфигурации)."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Sequence, Union

from ..config.elements import LetterPolicy, ListPunctuation
from ..enums import ListKind
from ._context import unwrap_doc
from .text import Span, TextContent, add_text


@dataclass(frozen=True)
class ListItem:
    """
    Элемент многоуровневого перечисления (ГОСТ 7.32-2017, п. 6.4.6, пример 4).

    content   — текст элемента;
    children  — вложенные элементы (строки, Span-последовательности или ListItem);
    kind      — тип вложенного перечисления (None — ``cfg.elements.lists.nested_default``,
                по умолчанию цифры «1)», как в примере 4).
    """

    content: TextContent
    children: Sequence["ListItemLike"] = field(default_factory=tuple)
    kind: ListKind | None = None


ListItemLike = Union[TextContent, ListItem]


def _plain_text(content: TextContent) -> str:
    if isinstance(content, str):
        return content
    if isinstance(content, Span):
        return content.text
    parts = []
    for seg in content:
        if isinstance(seg, str):
            parts.append(seg)
        elif isinstance(seg, Span):
            parts.append(seg.text)
        elif isinstance(seg, tuple) and seg:
            parts.append(str(seg[0]))
    return "".join(parts)


def _has_inner_punctuation(content: TextContent, punct: ListPunctuation) -> bool:
    """Есть ли в элементе знаки препинания (кроме завершающего разделителя и чисел)."""
    text = _plain_text(content).rstrip()
    terminal = tuple(punct.terminal_marks)
    while text and text.endswith(terminal):
        text = text[:-1].rstrip()
    text = re.sub(punct.numeric_join_regex, "", text)
    if punct.hyphen_as_dash_marker in text:  # дефис, набранный вместо тире
        return True
    return any(ch in punct.complex_chars for ch in text)


def _replace_trailing_separator(text: str, suffix: str, punct: ListPunctuation) -> str | None:
    """Вернуть текст с заменённым завершающим разделителем или None, если менять не нужно."""
    stripped = text.rstrip()
    if stripped.endswith(tuple(punct.separator_marks)):
        return stripped[:-1].rstrip() + suffix
    if stripped.endswith(tuple(punct.terminal_marks)):
        return text
    return None


def _with_suffix(content: TextContent, suffix: str, punct: ListPunctuation) -> TextContent:
    if not suffix:
        return content
    if isinstance(content, str):
        replaced = _replace_trailing_separator(content, suffix, punct)
        return replaced if replaced is not None else f"{content}{suffix}"
    if isinstance(content, Span):
        return [content, suffix]
    items = list(content)
    if not items:
        return suffix
    last = items[-1]
    if isinstance(last, str):
        replaced = _replace_trailing_separator(last, suffix, punct)
        if replaced is not None:
            items[-1] = replaced
            return items
    items.append(suffix)
    return items


def _split_item(item: ListItemLike) -> tuple[TextContent, list[ListItemLike], ListKind | None]:
    if isinstance(item, ListItem):
        children = list(item.children)
        return item.content, children, (item.kind if children else None)
    return item, [], None


def _iter_contents(items: Sequence[ListItemLike]):
    for item in items:
        content, children, _ = _split_item(item)
        yield content
        yield from _iter_contents(children)


def resolve_list_separator(items: Sequence[ListItemLike], punctuation: ListPunctuation | None = None) -> str:
    """
    Разделитель элементов перечисления по трактовке п. 6.4.6 ГОСТ 7.32-2017.

    Сложный разделитель (``sep_complex``, «;») — если перечисление многоуровневое или хотя бы в одном
    элементе есть знаки препинания; иначе простой (``sep_simple``, «,»). Правила — ``ListPunctuation``
    (в ``add_list`` берутся из ``cfg.elements.lists.punctuation``; без аргумента — умолчания ``ListPunctuation()``).
    """
    punct = punctuation if punctuation is not None else ListPunctuation()
    if any(_split_item(item)[1] for item in items):
        return punct.sep_complex
    if any(_has_inner_punctuation(c, punct) for c in _iter_contents(items)):
        return punct.sep_complex
    return punct.sep_simple


def _next_gost_letter_pos(word_pos: int, letters: LetterPolicy) -> int:
    """Сдвигает 1-based позицию в алфавите Word вперёд, пока буква запрещена ГОСТ."""
    while word_pos <= len(letters.alphabet) and letters.alphabet[word_pos - 1] in letters.forbidden:
        word_pos += 1
    return word_pos


def _numbering_plan(nh, cfg, kind: ListKind, count: int, level: int, strict_gost_letters: bool) -> list[tuple]:
    """Список (стиль, num_id) для каждого элемента одного уровня перечисления."""
    lists = cfg.elements.lists
    spec = lists.kind(kind)

    if kind is ListKind.LETTER:
        letters = lists.letters
        if strict_gost_letters and count > letters.max_items:
            if letters.overflow == "error":
                raise ValueError(
                    f"Буквенное перечисление не может содержать более {letters.max_items} элементов, получено: {count}"
                )
            # Переполнение: жёстко переключаем ВЕСЬ список на цифровое «1)»
            digit = lists.digit
            nid = nh.new_restarted_num(digit.numbering, ilvl=level, start=1)
            return [(digit.style, nid)] * count
        if strict_gost_letters:
            # В пределах лимита: нативный russianLower с перескоком через startOverride
            # Точки сегментации (1-based): 1 (а–ж), 9 (и–н), 15 (п–ц), 24 (ш–щ), 27 (э–я)
            plan = []
            word_pos = 0
            nid = None
            for _ in range(count):
                next_pos = _next_gost_letter_pos(word_pos + 1, letters)
                if nid is None or next_pos != word_pos + 1:
                    nid = nh.new_restarted_num(spec.numbering, ilvl=level, start=next_pos)
                word_pos = next_pos
                plan.append((spec.style, nid))
            return plan
        # strict_gost_letters=False — один список без пропусков
        nid = nh.new_restarted_num(spec.numbering, ilvl=level, start=1)
        return [(spec.style, nid)] * count

    if kind in (ListKind.DASH, ListKind.DIGIT):
        nid = nh.new_restarted_num(spec.numbering, ilvl=level, start=1)
        return [(spec.style, nid)] * count

    raise ValueError(f"Неподдерживаемый тип списка: {kind!r}")


def _render_level(
    doc,
    nh,
    cfg,
    items: list[ListItemLike],
    kind: ListKind,
    level: int,
    *,
    auto_punctuate: bool,
    separator: str,
    punct_end: str,
    is_tail: bool,
    strict_gost_letters: bool,
) -> list:
    punct = cfg.elements.lists.punctuation
    plan = _numbering_plan(nh, cfg, kind, len(items), level, strict_gost_letters)
    paragraphs = []
    for i, item in enumerate(items):
        content, children, child_kind = _split_item(item)
        is_last = i == len(items) - 1
        if auto_punctuate:
            if children:
                suffix = punct.before_children
            elif is_last and is_tail:
                suffix = punct_end
            else:
                suffix = separator
            content = _with_suffix(content, suffix, punct)
        style, nid = plan[i]
        paragraphs.append(add_text(doc, content, style=style, num_id=nid, ilvl=level))
        if children:
            paragraphs.extend(
                _render_level(
                    doc,
                    nh,
                    cfg,
                    children,
                    child_kind if child_kind is not None else cfg.elements.lists.nested_default,
                    level + 1,
                    auto_punctuate=auto_punctuate,
                    separator=separator,
                    punct_end=punct_end,
                    is_tail=is_tail and is_last,
                    strict_gost_letters=strict_gost_letters,
                )
            )
    return paragraphs


def add_list(
    doc,
    items: Sequence[ListItemLike],
    kind: ListKind = ListKind.DASH,
    *,
    level: int = 0,
    auto_punctuate: bool | None = None,
    punct_separator: str | None = None,
    punct_end: str | None = None,
    strict_gost_letters: bool | None = None,
) -> list:
    """
    Вставить перечисление заданного типа ListKind на уровне level (ilvl=0, 1, 2...).

    Внутри для каждого элемента вызывается базовая функция add_text() со стилем и схемой нумерации
    из ``cfg.elements.lists``, уровнем ilvl=level и перезапущенным num_id.

    Элемент может быть ListItem с вложенными элементами (children) — тогда весь
    многоуровневый список строится одним вызовом.

    auto_punctuate (None — ``lists.punctuation.auto``): True расставляет знаки, False — оставить текст как есть:
      - элемент с вложенным перечислением заканчивается ``punctuation.before_children`` («:»);
      - разделитель punct_separator; при None выбирается автоматически
        (см. resolve_list_separator): «;» для многоуровневого перечисления или если
        хотя бы в одном элементе есть знаки препинания, иначе «,»;
      - последний элемент всего перечисления заканчивается punct_end (None — ``punctuation.end``, «.»).
    strict_gost_letters (None — ``lists.letters.strict``) — буквенные списки по ГОСТ (без запрещённых букв).
    """
    _raw_doc, cfg, nh, _fn = unwrap_doc(doc)
    lists = cfg.elements.lists
    items_list = list(items)
    if not items_list:
        return []

    if auto_punctuate is None:
        auto_punctuate = lists.punctuation.auto
    if punct_end is None:
        punct_end = lists.punctuation.end
    if strict_gost_letters is None:
        strict_gost_letters = lists.letters.strict

    if kind is ListKind.BIBLIOGRAPHY:
        if any(_split_item(item)[1] for item in items_list):
            raise ValueError("Список источников не поддерживает вложенные элементы")
        spec = lists.bibliography
        nid = nh.new_restarted_num(spec.numbering, ilvl=level, start=1)
        return [
            add_text(
                doc,
                _split_item(item)[0],
                style=spec.style,
                num_id=nid,
                ilvl=level,
            )
            for item in items_list
        ]

    separator = (
        punct_separator
        if punct_separator is not None
        else resolve_list_separator(items_list, lists.punctuation)
    )
    return _render_level(
        doc,
        nh,
        cfg,
        items_list,
        kind,
        level,
        auto_punctuate=auto_punctuate,
        separator=separator,
        punct_end=punct_end,
        is_tail=True,
        strict_gost_letters=strict_gost_letters,
    )


def add_dash_list(
    doc,
    items: Sequence[ListItemLike],
    *,
    level: int = 0,
    auto_punctuate: bool | None = None,
    punct_separator: str | None = None,
) -> list:
    """Вставить маркированное перечисление с тире."""
    return add_list(
        doc,
        items,
        kind=ListKind.DASH,
        level=level,
        auto_punctuate=auto_punctuate,
        punct_separator=punct_separator,
    )


def add_letter_list(
    doc,
    items: Sequence[ListItemLike],
    *,
    level: int = 0,
    auto_punctuate: bool | None = None,
    strict_gost_letters: bool | None = None,
    punct_separator: str | None = None,
) -> list:
    """Вставить буквенное перечисление а), б), в)..."""
    return add_list(
        doc,
        items,
        kind=ListKind.LETTER,
        level=level,
        auto_punctuate=auto_punctuate,
        strict_gost_letters=strict_gost_letters,
        punct_separator=punct_separator,
    )


def add_digit_list(
    doc,
    items: Sequence[ListItemLike],
    *,
    level: int = 0,
    auto_punctuate: bool | None = None,
    punct_separator: str | None = None,
) -> list:
    """Вставить цифровое перечисление 1), 2), 3)... (уровень level=0, 1, 2...)."""
    return add_list(
        doc,
        items,
        kind=ListKind.DIGIT,
        level=level,
        auto_punctuate=auto_punctuate,
        punct_separator=punct_separator,
    )


def add_bibliography(
    doc,
    items: Sequence[TextContent],
    *,
    level: int = 0,
) -> list:
    """Вставить нумерованный список использованных источников (1., 2., 3.)."""
    return add_list(doc, items, kind=ListKind.BIBLIOGRAPHY, level=level)
