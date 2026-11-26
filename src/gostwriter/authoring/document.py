"""Высокоуровневый класс GostDocument и фабрики создания/открытия документов."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Sequence

import docx

from ..config import DocConfig, get_preset, load_config
from ..enums import (
    AppendixStatus,
    BuiltinParagraphStyle,
    ListKind,
    ParagraphStyle,
    StandardPreset,
)
from ..setup import setup_document
from .blocks import (
    add_appendix_heading,
    add_callout_box,
    add_code_block,
    add_example,
    add_note,
    add_toc,
)
from .editor import (
    ConversionReport,
    convert_to_preset,
    fill_placeholders,
    find_heading,
    find_paragraph,
    find_paragraphs,
    find_table,
    find_tables,
    insert_after,
    insert_at_section_end,
    insert_before,
    insert_list_after,
    insert_list_before,
    insert_text_after,
    insert_text_before,
    remove_block,
    replace_text,
)
from ._context import remember_config
from ._util import UNSET
from .footnotes import FootnoteManager
from .formulas import add_explication, add_formula
from .lists import (
    ListItemLike,
    add_bibliography,
    add_dash_list,
    add_digit_list,
    add_letter_list,
    add_list,
)
from .media import add_figure
from .tables import add_table
from .text import TextContent, add_heading, add_point, add_text


# Пресет по умолчанию везде один: ГОСТ 7.32-2017 (README и skills/*/SKILL.md: «по умолчанию всегда GOST_732_2017»).
DEFAULT_PRESET = StandardPreset.GOST_732_2017


def _resolve_config(
    config: DocConfig | StandardPreset | str | Path | None,
    default_preset: StandardPreset | str = DEFAULT_PRESET,
) -> DocConfig:
    """Привести аргумент ``config`` к ``DocConfig``: готовый конфиг как есть; ``Path`` или строка на ``.toml`` —
    файл TOML v2 (``load_config``); другая строка / StandardPreset — сборка пресета по имени; None — пресет
    ``default_preset`` (по умолчанию ГОСТ 7.32-2017)."""
    if config is None:
        return get_preset(default_preset)
    if isinstance(config, DocConfig):
        return config
    if isinstance(config, Path) or (isinstance(config, str) and config.strip().lower().endswith(".toml")):
        return load_config(config)
    if isinstance(config, (StandardPreset, str)):
        return get_preset(config)
    raise TypeError(
        "config должен быть DocConfig, StandardPreset, именем пресета, путём к .toml или None, "
        f"получено: {type(config).__name__}"
    )


class GostDocument:
    """
    Удобная обёртка над python-docx для создания, неразрушающего открытия,
    позиционного редактирования и конвертации документов (.docx / .dotx).
    """

    def __init__(
        self,
        config: DocConfig | StandardPreset | str | Path | None = None,
        raw_doc: docx.Document | None = None,
        *,
        preserve_existing: bool = False,
        apply_styles: bool = True,
        apply_page_setup: bool = True,
        apply_headers_footers: bool = True,
    ) -> None:
        self.config: DocConfig = _resolve_config(config)
        self.raw_doc: docx.Document = raw_doc if raw_doc is not None else docx.Document()
        ctx = setup_document(
            self.raw_doc,
            self.config,
            preserve_existing=preserve_existing,
            apply_styles=apply_styles,
            apply_page_setup=apply_page_setup,
            apply_headers_footers=apply_headers_footers,
        )
        remember_config(self.raw_doc, self.config)
        self.numbering = ctx.numbering
        self.footnotes = FootnoteManager(
            self.raw_doc,
            self.config.elements.footnote,
            styles=self.config.styles,
        )
        self.raw_doc._gostwriter_footnotes = self.footnotes

    # --- Создание содержимого ---

    def add_text(
        self,
        content: TextContent = "",
        style: ParagraphStyle | BuiltinParagraphStyle | str | None = None,
        **kwargs: Any,
    ):
        """Вставить абзац с заданным стилем (ключ / Enum / имя; None — ``cfg.elements.body_style``)."""
        return add_text(self, content, style=style, **kwargs)

    def add_heading(self, title: str, level: int = 1, *, numbered: bool = True, in_toc: bool = True):
        """Вставить заголовок раздела, подраздела, пункта, подпункта или структурного элемента."""
        return add_heading(self, title, level=level, numbered=numbered, in_toc=in_toc)

    def add_point(self, content: TextContent):
        """Вставить нумерованный пункт без заголовка."""
        return add_point(self, content)

    def add_list(
        self,
        items: Sequence[ListItemLike],
        kind: ListKind = ListKind.DASH,
        *,
        level: int = 0,
        auto_punctuate: bool | None = None,
        punct_separator: str | None = None,
        punct_end: str | None = None,
        strict_gost_letters: bool | None = None,
    ) -> list:
        """Вставить перечисление любого типа ListKind (внутри вызывает add_text)."""
        return add_list(
            self,
            items,
            kind=kind,
            level=level,
            auto_punctuate=auto_punctuate,
            punct_separator=punct_separator,
            punct_end=punct_end,
            strict_gost_letters=strict_gost_letters,
        )

    def add_dash_list(
        self,
        items: Sequence[ListItemLike],
        *,
        level: int = 0,
        auto_punctuate: bool | None = None,
        punct_separator: str | None = None,
    ) -> list:
        """Вставить маркированное перечисление с тире."""
        return add_dash_list(
            self, items, level=level, auto_punctuate=auto_punctuate, punct_separator=punct_separator
        )

    def add_letter_list(
        self,
        items: Sequence[ListItemLike],
        *,
        level: int = 0,
        auto_punctuate: bool | None = None,
        strict_gost_letters: bool | None = None,
        punct_separator: str | None = None,
    ) -> list:
        """Вставить буквенное перечисление а), б), в)..."""
        return add_letter_list(
            self,
            items,
            level=level,
            auto_punctuate=auto_punctuate,
            strict_gost_letters=strict_gost_letters,
            punct_separator=punct_separator,
        )

    def add_digit_list(
        self,
        items: Sequence[ListItemLike],
        *,
        level: int = 0,
        auto_punctuate: bool | None = None,
        punct_separator: str | None = None,
    ) -> list:
        """Вставить цифровое перечисление 1), 2), 3)... (уровень level=0, 1, 2...)."""
        return add_digit_list(
            self, items, level=level, auto_punctuate=auto_punctuate, punct_separator=punct_separator
        )

    def add_bibliography(self, items: Sequence[TextContent], *, level: int = 0) -> list:
        """Вставить список использованных источников (1., 2., 3.)."""
        return add_bibliography(self, items, level=level)

    def add_toc(self, levels: str | None = None, *, heading: str | None = UNSET, placeholder: str | None = None):  # type: ignore[assignment]
        """Вставить автособираемое оглавление Word (TOC); умолчания — ``cfg.elements.toc``."""
        return add_toc(self, levels=levels, heading=heading, placeholder=placeholder)

    def add_note(self, content: TextContent | Sequence[TextContent]):
        """Вставить одиночное или множественное Примечание."""
        return add_note(self, content)

    def add_example(self, content: TextContent | Sequence[TextContent]):
        """Вставить одиночный или множественный Пример."""
        return add_example(self, content)

    def add_code_block(self, lines: Sequence[str], caption: str | None = None):
        """Вставить блок программного кода."""
        return add_code_block(self, lines, caption=caption)

    def add_appendix_heading(self, code: str, status: AppendixStatus | str, title: str):
        """Вставить заголовок приложения."""
        return add_appendix_heading(self, code, status, title)

    def add_callout_box(self, title: str, builder_fn: Callable[[object, object], None], *, width_mm: float | None = None):
        """Вставить обособленную иллюстративную рамку."""
        return add_callout_box(self, title, builder_fn, width_mm=width_mm)

    def add_table(self, headers, rows, col_widths_mm, **kwargs):
        """Вставить ГОСТ-таблицу."""
        return add_table(self, headers, rows, col_widths_mm, **kwargs)

    def add_figure(self, img_path: str | Path, caption: TextContent, **kwargs):
        """Вставить иллюстрацию с подписью."""
        return add_figure(self, img_path, caption, **kwargs)

    def add_formula(
        self,
        omath_inner_xml: str,
        number_str: str | None = None,
        punct: str = "",
        *,
        explication: Sequence[tuple[TextContent, str]] | None = None,
    ):
        """Вставить формулу OMML с опциональной автоматической экспликацией."""
        return add_formula(self, omath_inner_xml, number_str=number_str, punct=punct, explication=explication)

    def add_explication(self, items: Sequence[tuple[TextContent, str]]) -> list:
        """Вставить блок расшифровки символов ('где ...')."""
        return add_explication(self, items)

    def add_footnote(self, paragraph, text_str: str, *, mark: str | None = None) -> int:
        """Добавить постраничную сноску к указанному абзацу."""
        return self.footnotes.add_footnote(paragraph, text_str, mark=mark)

    def write(self, markup, /, *, base_dir: str | Path | None = None, **objects: Any) -> None:
        """Добавить содержимое из разметки GWML (``objects`` доступны в атрибутах как ``@name``)."""
        from ..markup.api import _write, caller_source

        _write(self, markup, base_dir=base_dir, objects=objects, source=caller_source(1))

    # --- Поиск, позиционная вставка и редактирование ---

    def find_paragraphs(self, query: str | None = None, **kwargs: Any):
        """Найти абзацы в документе."""
        return find_paragraphs(self, query, **kwargs)

    def find_paragraph(self, query: str | None = None, **kwargs: Any):
        """Найти один абзац по критериям."""
        return find_paragraph(self, query, **kwargs)

    def find_heading(self, title_query: str, **kwargs: Any):
        """Найти заголовок раздела/подраздела."""
        return find_heading(self, title_query, **kwargs)

    def find_tables(self, **kwargs: Any):
        """Найти таблицы в документе."""
        return find_tables(self, **kwargs)

    def find_table(self, **kwargs: Any):
        """Найти одну таблицу."""
        return find_table(self, **kwargs)

    def insert_before(self, anchor, *, replace_anchor: bool = False):
        """Контекстный менеджер вставки новых элементов перед якорем."""
        return insert_before(self, anchor, replace_anchor=replace_anchor)

    def insert_after(self, anchor, *, replace_anchor: bool = False):
        """Контекстный менеджер вставки новых элементов после якоря."""
        return insert_after(self, anchor, replace_anchor=replace_anchor)

    def insert_at_section_end(self, heading_query: str, *, level: int | None = None):
        """Контекстный менеджер вставки в конец указанного раздела."""
        return insert_at_section_end(self, heading_query, level=level)

    def insert_text_before(self, anchor, content: TextContent, *, style: ParagraphStyle | str | None = None, **kwargs: Any):
        """Вставить один абзац со стилем перед якорем."""
        return insert_text_before(self, anchor, content, style=style, **kwargs)

    def insert_text_after(self, anchor, content: TextContent, *, style: ParagraphStyle | str | None = None, **kwargs: Any):
        """Вставить один абзац со стилем после якоря."""
        return insert_text_after(self, anchor, content, style=style, **kwargs)

    def insert_list_before(self, anchor, items: Sequence[TextContent], **kwargs: Any) -> list:
        """Вставить список перед якорем."""
        return insert_list_before(self, anchor, items, **kwargs)

    def insert_list_after(self, anchor, items: Sequence[TextContent], **kwargs: Any) -> list:
        """Вставить список после якоря."""
        return insert_list_after(self, anchor, items, **kwargs)

    def replace_text(self, old: str, new: str, **kwargs: Any) -> int:
        """Заменить текст по всему документу с сохранением форматирования."""
        return replace_text(self, old, new, **kwargs)

    def fill_placeholders(self, mapping: dict[str, Any], **kwargs: Any) -> int:
        """Заполнить шаблонные переменные {{KEY}} по всему документу."""
        return fill_placeholders(self, mapping, **kwargs)

    def remove_block(self, target) -> None:
        """Удалить абзац, таблицу или список объектов из документа."""
        remove_block(target)

    def convert_to_preset(
        self,
        config: DocConfig | StandardPreset | str | Path = StandardPreset.GOST_732_2017,
        **kwargs: Any,
    ) -> ConversionReport:
        """Перевести текущий документ в заданную конфигурацию (DocConfig, имя, StandardPreset или путь к .toml) без потери контента."""
        return convert_to_preset(self, config, **kwargs)

    # --- Финализация и сохранение ---

    def finalize(self) -> None:
        """Подготовить XML-части перед сохранением."""
        self.footnotes.finalize_blob()

    def save_docx(self, path: str | Path) -> Path:
        """Сохранить документ в формате .docx."""
        from ..exporters.docx_writer import save_docx

        return save_docx(self, path)

    def save_dotx(self, path: str | Path) -> Path:
        """Сохранить документ как шаблон Microsoft Word в формате .dotx."""
        from ..exporters.dotx_writer import save_dotx

        return save_dotx(self, path)

    def save(self, path: str | Path) -> Path:
        """Сохранить документ, выбрав .docx или .dotx по расширению файла."""
        out = Path(path)
        if out.suffix.lower() == ".dotx":
            return self.save_dotx(out)
        return self.save_docx(out)


def create_document(config: DocConfig | StandardPreset | str | Path | None = None) -> GostDocument:
    """
    Создать новый настроенный документ Word (GostDocument) по ``DocConfig``, имени пресета,
    ``StandardPreset`` (GOST_732_2017 / VKR_DIK_2018) или файлу TOML v2 (``Path`` / строка на ``.toml``).
    Без аргумента — пресет ГОСТ 7.32-2017.
    """
    return GostDocument(config=_resolve_config(config))


def open_document(
    path: str | Path,
    config: DocConfig | StandardPreset | str | Path | None = None,
    *,
    apply_preset: bool = False,
    convert_builtin_styles: bool = True,
    clear_direct_formatting: bool = True,
    restyle_tables: bool = False,
    update_headers: bool = True,
) -> GostDocument:
    """
    Безопасно открыть существующий документ (.docx или .dotx) для редактирования.

    По умолчанию (apply_preset=False) сохраняет все существующие стили, поля страницы,
    колонтитулы, списки и сноски исходного документа, лишь добавляя недостающие
    стили для вставки новых элементов (``config`` — DocConfig, имя пресета, путь к .toml или None = ГОСТ 7.32-2017).

    При apply_preset=True переводит весь открытый документ в указанную конфигурацию без уничтожения содержимого.
    """
    from ..exporters.dotx_writer import open_raw_package

    raw_doc = open_raw_package(path)
    cfg = _resolve_config(config)

    gdoc = GostDocument(
        config=cfg,
        raw_doc=raw_doc,
        preserve_existing=True,
        apply_styles=False,
        apply_page_setup=False,
        apply_headers_footers=False,
    )

    if apply_preset:
        gdoc.convert_to_preset(
            cfg,
            convert_builtin_styles=convert_builtin_styles,
            clear_direct_formatting=clear_direct_formatting,
            restyle_tables=restyle_tables,
            update_headers=update_headers,
        )

    return gdoc
