"""Таблица стилей конфигурации v2: абзацные, символьные и табличные стили.

Контракт для setup/ и authoring/:

* Ключи стилей — строки snake_case (``"heading_1"``, ``"table_caption"``, ``"builtin_heading_1"``, ``"toc_1"``,
  ``"footnote_text"``, ``"inline_code"``). Везде, где принимается ключ, можно передать и член enum
  ``ParagraphStyle`` / ``BuiltinParagraphStyle`` / ``CharacterStyle`` (см. ``PARAGRAPH_STYLE_KEYS`` и т. д.).
* ``ParagraphStyleDef.name`` — имя стиля в Word (то, что ищется в ``doc.styles[name]``), ``style_id`` — styleId
  в XML. Для встроенных стилей Word (``builtin=True``: Heading 1..9, toc 1..4, Footnote Text) оба поля
  описывают УЖЕ существующий в шаблоне python-docx стиль: setup не должен создавать их и не должен
  назначать ``style_id`` (если стиля вдруг нет — ``add_style(name, builtin=True)``).
* setup записывает КАЖДЫЙ стиль «как есть» (значения именно этого определения, без слияния по ``base``).
  ``StyleSheet.resolved`` — для отладки/дампа, XML по нему не пишется.
* Порядок ключей в ``StyleSheet.paragraph`` — порядок создания пользовательских стилей в styles.xml.
"""

from __future__ import annotations

import copy
from dataclasses import dataclass, field, fields
from typing import Any, Literal

from ..enums import BuiltinParagraphStyle, CharacterStyle, ParagraphStyle
from .errors import ConfigError
from .primitives import BorderLine, NumberingRef, ParaProps, RunProps

# --------------------------------------------------------------------------------------
# Таблицы соответствия enum -> ключ стиля
# --------------------------------------------------------------------------------------

PARAGRAPH_STYLE_KEYS: dict[ParagraphStyle, str] = {
    ParagraphStyle.NORMAL: "normal",
    ParagraphStyle.NO_INDENT: "no_indent",
    ParagraphStyle.HEADING_1: "heading_1",
    ParagraphStyle.HEADING_2: "heading_2",
    ParagraphStyle.HEADING_3: "heading_3",
    ParagraphStyle.HEADING_4: "heading_4",
    ParagraphStyle.HEADING_5: "heading_5",
    ParagraphStyle.HEADING_6: "heading_6",
    ParagraphStyle.HEADING_7: "heading_7",
    ParagraphStyle.HEADING_8: "heading_8",
    ParagraphStyle.HEADING_9: "heading_9",
    ParagraphStyle.POINT: "point",
    ParagraphStyle.HEADING_UNNUMBERED: "heading_unnumbered",
    ParagraphStyle.HEADING_NO_TOC: "heading_no_toc",
    ParagraphStyle.TABLE_BODY: "table_body",
    ParagraphStyle.TABLE_HEADER: "table_header",
    ParagraphStyle.TABLE_CAPTION: "table_caption",
    ParagraphStyle.CODE_BLOCK: "code_block",
    ParagraphStyle.LIST_DASH: "list_dash",
    ParagraphStyle.LIST_ALPHA: "list_alpha",
    ParagraphStyle.LIST_DIGIT: "list_digit",
    ParagraphStyle.FIGURE: "figure",
    ParagraphStyle.FIGURE_CAPTION: "figure_caption",
    ParagraphStyle.FORMULA: "formula",
    ParagraphStyle.EXPLICATION: "explication",
    ParagraphStyle.NOTE: "note",
    ParagraphStyle.EXAMPLE: "example",
    ParagraphStyle.BIBLIOGRAPHY: "bibliography",
    ParagraphStyle.APPENDIX: "appendix",
    ParagraphStyle.APPENDIX_NUM: "appendix_num",
    ParagraphStyle.APPENDIX_STATUS: "appendix_status",
    ParagraphStyle.APPENDIX_TITLE: "appendix_title",
    ParagraphStyle.HEADER: "header",
}

BUILTIN_STYLE_KEYS: dict[BuiltinParagraphStyle, str] = {
    **{getattr(BuiltinParagraphStyle, f"HEADING_{i}"): f"builtin_heading_{i}" for i in range(1, 10)},
    BuiltinParagraphStyle.TOC_1: "toc_1",
    BuiltinParagraphStyle.TOC_2: "toc_2",
    BuiltinParagraphStyle.TOC_3: "toc_3",
    BuiltinParagraphStyle.TOC_4: "toc_4",
    BuiltinParagraphStyle.FOOTNOTE_TEXT: "footnote_text",
}

CHARACTER_STYLE_KEYS: dict[CharacterStyle, str] = {
    CharacterStyle.INLINE_CODE: "inline_code",
    CharacterStyle.LETTER_SPACED: "letter_spaced",
    CharacterStyle.TERM_BOLD: "term_bold",
}

_ENUM_KEYS: dict[Any, str] = {**PARAGRAPH_STYLE_KEYS, **BUILTIN_STYLE_KEYS, **CHARACTER_STYLE_KEYS}


# --------------------------------------------------------------------------------------
# Определения стилей
# --------------------------------------------------------------------------------------


@dataclass
class ParagraphStyleDef:
    """Абзацный стиль Word."""

    name: str                                   # имя в Word ("Заголовок 1 (Раздел)", "Heading 1", "Normal")
    style_id: str                               # styleId в XML ("GostH1", "Heading1")
    base: str | None = field(default="normal", metadata={"ref": "paragraph"})  # ключ родителя; None — без base
    next: str | None = field(default=None, metadata={"ref": "paragraph"})      # ключ следующего стиля; "self" — сам
    run: RunProps = field(default_factory=RunProps)
    para: ParaProps = field(default_factory=ParaProps)
    numbering: NumberingRef | None = None       # None -> numPr очистить
    gallery: bool = True                        # style.quick_style (показывать в ленте «Стили»)
    priority: int = 99                          # style.priority
    hidden: bool = False                        # style.hidden
    unhide_when_used: bool = False              # style.unhide_when_used
    builtin: bool = False                       # встроенный стиль Word: уже есть в шаблоне, не создавать


@dataclass
class CharacterStyleDef:
    """Символьный стиль Word."""

    name: str
    style_id: str
    base: str | None = field(default=None, metadata={"ref": "character"})
    run: RunProps = field(default_factory=RunProps)
    gallery: bool = True
    priority: int = 99


@dataclass
class CellMargins:
    """Внутренние поля ячеек таблицы в dxa (порядок аргументов set_table_cell_margins)."""

    top: int = 45
    bottom: int = 45
    left: int = 90
    right: int = 90


@dataclass
class TableBorders:
    """Границы таблицы (порядок записи в XML: top, left, bottom, right, insideH, insideV)."""

    top: BorderLine = field(default_factory=BorderLine)
    bottom: BorderLine = field(default_factory=BorderLine)
    left: BorderLine = field(default_factory=BorderLine)
    right: BorderLine = field(default_factory=BorderLine)
    inside_h: BorderLine = field(default_factory=BorderLine)
    inside_v: BorderLine = field(default_factory=BorderLine)


@dataclass
class TableFormat:
    """Набор прямого форматирования таблицы (tblBorders, tblCellMar, выравнивание, макет)."""

    align: Literal["left", "center", "right"] = "center"
    layout: Literal["fixed", "autofit"] = "fixed"       # "fixed" == table.autofit = False
    borders: TableBorders = field(default_factory=TableBorders)
    cell_margins: CellMargins = field(default_factory=CellMargins)
    cell_valign: Literal["top", "center", "bottom"] | None = "center"  # None — не задавать
    repeat_header: bool = True        # w:tblHeader у строк шапки
    cant_split_rows: bool = True      # w:cantSplit у строк


StyleDef = ParagraphStyleDef | CharacterStyleDef | TableFormat


def nil_border() -> BorderLine:
    """Скрытая граница (``w:val="nil"``)."""
    return BorderLine(style="nil", size_eighths=0, color="auto", space_pt=0)


# --------------------------------------------------------------------------------------
# StyleSheet
# --------------------------------------------------------------------------------------


@dataclass
class StyleSheet:
    """Все стили документа: абзацные, символьные и табличные форматы + docDefaults.

    API (все методы принимают ``str``-ключ или член enum ``ParagraphStyle`` / ``BuiltinParagraphStyle`` /
    ``CharacterStyle``; строка, не являющаяся ключом, ищется ещё и по ``name`` стиля — так работают старые вызовы
    вида ``style="Normal"``):

    * ``key_of(x)`` -> str; ``x in sheet``; ``sheet[x]`` / ``sheet.get(x, default=None)`` — определение
      (поиск: paragraph, character, table);
    * ``add(key, style, replace=False)`` — тип определяет словарь;
    * ``update(key, *, run=None, para=None, **top)`` — точечное изменение полей;
    * ``derive(src, new_key, *, name, style_id, run=None, para=None, **changes)`` — копия с изменениями;
    * ``remove(key)``; ``resolved(key)`` — определение с учётом цепочки ``base`` (для отладки).
    """

    doc_defaults: RunProps = field(default_factory=RunProps)   # w:docDefaults/w:rPrDefault
    paragraph: dict[str, ParagraphStyleDef] = field(default_factory=dict)
    character: dict[str, CharacterStyleDef] = field(default_factory=dict)
    table: dict[str, TableFormat] = field(default_factory=dict)

    # ---- ключи ----

    def key_of(self, style: Any) -> str:
        """Ключ стиля по строке-ключу, строке-имени или члену enum."""
        if isinstance(style, str) and not isinstance(style, (ParagraphStyle, BuiltinParagraphStyle, CharacterStyle)):
            if style in self.paragraph or style in self.character or style in self.table:
                return style
            for key, st in self.paragraph.items():
                if st.name == style or st.style_id == style:
                    return key
            for key, st in self.character.items():
                if st.name == style or st.style_id == style:
                    return key
            if style.strip().lower() in {"обычный", "normal"} and "normal" in self.paragraph:
                return "normal"
            raise KeyError(f"Стиль {style!r} не найден в StyleSheet.")
        try:
            key = _ENUM_KEYS[style]
        except (KeyError, TypeError):
            raise KeyError(f"Стиль {style!r} не найден в StyleSheet.") from None
        return key

    def __contains__(self, style: Any) -> bool:
        try:
            key = self.key_of(style)
        except KeyError:
            return False
        return key in self.paragraph or key in self.character or key in self.table

    def __getitem__(self, style: Any) -> StyleDef:
        key = self.key_of(style)
        for store in (self.paragraph, self.character, self.table):
            if key in store:
                return store[key]
        raise KeyError(f"Стиль {key!r} не найден в StyleSheet.")

    def get(self, style: Any, default: Any = None) -> Any:
        try:
            return self[style]
        except KeyError:
            return default

    def _store_of(self, key: str) -> dict:
        for store in (self.paragraph, self.character, self.table):
            if key in store:
                return store
        raise KeyError(f"Стиль {key!r} не найден в StyleSheet.")

    # ---- изменение ----

    def add(self, key: str, style: StyleDef, *, replace: bool = False) -> None:
        """Добавить стиль; существующий ключ без ``replace=True`` -> ``ConfigError``."""
        if isinstance(style, ParagraphStyleDef):
            store = self.paragraph
        elif isinstance(style, CharacterStyleDef):
            store = self.character
        elif isinstance(style, TableFormat):
            store = self.table
        else:
            raise ConfigError(f"неподдерживаемый тип стиля {type(style).__name__}", f"styles.{key}")
        if not replace and (key in self.paragraph or key in self.character or key in self.table):
            raise ConfigError(f"стиль {key!r} уже существует", f"styles.{key}")
        store[key] = style

    def update(self, style: Any, *, run: dict[str, Any] | None = None, para: dict[str, Any] | None = None, **top: Any) -> None:
        """Изменить поля стиля: ``run={...}`` -> RunProps, ``para={...}`` -> ParaProps, ``top`` -> поля самого стиля."""
        key = self.key_of(style)
        st = self[key]
        if run:
            if not hasattr(st, "run"):
                raise ConfigError("у этого стиля нет run-свойств", f"styles.{key}.run")
            _set_fields(st.run, run, f"styles.{key}.run")
        if para:
            if not isinstance(st, ParagraphStyleDef):
                raise ConfigError("у этого стиля нет para-свойств", f"styles.{key}.para")
            _set_fields(st.para, para, f"styles.{key}.para")
        if top:
            _set_fields(st, top, f"styles.{key}")

    def derive(
        self,
        src: Any,
        new_key: str,
        *,
        name: str,
        style_id: str,
        run: dict[str, Any] | None = None,
        para: dict[str, Any] | None = None,
        **changes: Any,
    ) -> None:
        """Создать ``new_key`` как глубокую копию ``src`` с новыми ``name``/``style_id`` и изменениями."""
        src_key = self.key_of(src)
        new = copy.deepcopy(self[src_key])
        if isinstance(new, TableFormat):
            raise ConfigError("derive для TableFormat не поддерживается (используйте add)", f"styles.{src_key}")
        new.name = name
        new.style_id = style_id
        if run:
            _set_fields(new.run, run, f"styles.{new_key}.run")
        if para:
            if not isinstance(new, ParagraphStyleDef):
                raise ConfigError("у символьного стиля нет para-свойств", f"styles.{new_key}.para")
            _set_fields(new.para, para, f"styles.{new_key}.para")
        if changes:
            _set_fields(new, changes, f"styles.{new_key}")
        self.add(new_key, new)

    def remove(self, style: Any) -> None:
        """Удалить стиль (ссылки на него из других стилей/elements не чистятся — см. ``DocConfig.validate``)."""
        key = self.key_of(style)
        del self._store_of(key)[key]

    def reorder_paragraph(self, first: list[str]) -> None:
        """Переставить абзацные стили: сначала ``first`` (в этом порядке), затем остальные в прежнем порядке."""
        head = {k: self.paragraph[k] for k in first}
        tail = {k: v for k, v in self.paragraph.items() if k not in head}
        self.paragraph = {**head, **tail}

    # ---- слияние по base ----

    def resolved(self, style: Any) -> ParagraphStyleDef | CharacterStyleDef:
        """Определение с учётом цепочки ``base``: ``None``-поля run/para (и numbering) берутся у ближайшего предка."""
        key = self.key_of(style)
        st = self[key]
        if isinstance(st, TableFormat):
            return copy.deepcopy(st)  # type: ignore[return-value]
        store = self.paragraph if isinstance(st, ParagraphStyleDef) else self.character
        chain: list[Any] = []
        seen: set[str] = set()
        cur_key: str | None = key
        while cur_key is not None:
            if cur_key in seen:
                raise ConfigError(f"цикл в цепочке base: {' -> '.join(list(seen) + [cur_key])}", f"styles.{key}.base")
            seen.add(cur_key)
            if cur_key not in store:
                raise ConfigError(f"base {cur_key!r} не найден", f"styles.{key}.base")
            node = store[cur_key]
            chain.append(node)
            cur_key = node.base
        out = copy.deepcopy(st)
        for ancestor in chain[1:]:
            _fill_none(out.run, ancestor.run)
            if isinstance(out, ParagraphStyleDef):
                _fill_none(out.para, ancestor.para)
                if out.numbering is None and ancestor.numbering is not None:
                    out.numbering = copy.deepcopy(ancestor.numbering)
        return out


def _set_fields(obj: Any, values: dict[str, Any], path: str) -> None:
    valid = {f.name for f in fields(obj)}
    for k, v in values.items():
        if k not in valid:
            raise ConfigError(f"неизвестное поле {k!r} (допустимые: {sorted(valid)})", f"{path}.{k}")
        setattr(obj, k, copy.deepcopy(v))


def _fill_none(dst: Any, src: Any) -> None:
    for f in fields(dst):
        if getattr(dst, f.name) is None:
            value = getattr(src, f.name)
            if value is not None:
                setattr(dst, f.name, copy.deepcopy(value))
