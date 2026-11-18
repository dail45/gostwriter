"""Высокоуровневый класс GostDocument и фабрики создания/открытия документов."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Sequence

import docx

from ..config import StyleConfig, load_config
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
from .footnotes import FootnoteManager
from .formulas import add_explication, add_formula
from .lists import (
    add_bibliography,
    add_dash_list,
    add_digit_list,
    add_letter_list,
    add_list,
    add_nested_digit_list,
)
from .media import add_figure
from .tables import add_table
from .text import TextContent, add_heading, add_point, add_text


class GostDocument:
    """
    Удобная обёртка над python-docx для создания, неразрушающего открытия,
    позиционного редактирования и конвертации документов (.docx / .dotx).
    """

    def __init__(
        self,
        config: StyleConfig | None = None,
        raw_doc: docx.Document | None = None,
        *,
        preserve_existing: bool = False,
        apply_styles: bool = True,
        apply_page_setup: bool = True,
        apply_headers_footers: bool = True,
    ) -> None:
        self.config: StyleConfig = config or StyleConfig()
        self.raw_doc: docx.Document = raw_doc if raw_doc is not None else docx.Document()
        ctx = setup_document(
            self.raw_doc,
            self.config,
            preserve_existing=preserve_existing,
            apply_styles=apply_styles,
            apply_page_setup=apply_page_setup,
            apply_headers_footers=apply_headers_footers,
        )
        self.numbering = ctx.numbering
        self.footnotes = FootnoteManager(
            self.raw_doc,
            closing_paren=self.config.footnote_closing_paren,
            font_name=self.config.font_body,
            size_pt=self.config.size_footnote_pt,
        )
        self.raw_doc._word_style_footnotes = self.footnotes

    # --- Создание содержимого ---

    def add_text(
        self,
        content: TextContent = "",
        style: ParagraphStyle | BuiltinParagraphStyle | str = ParagraphStyle.NORMAL,
        **kwargs: Any,
    ):
        """Вставить абзац с заданным стилем из ParagraphStyle."""
        return add_text(self, content, style=style, **kwargs)

    def add_heading(self, title: str, level: int = 1, *, numbered: bool = True, in_toc: bool = True):
        """Вставить заголовок раздела, подраздела, пункта, подпункта или структурного элемента."""
        return add_heading(self, title, level=level, numbered=numbered, in_toc=in_toc)

    def add_point(self, content: TextContent):
        """Вставить нумерованный пункт без заголовка."""
        return add_point(self, content)

    def add_list(
        self,
        items: Sequence[TextContent],
        kind: ListKind = ListKind.DASH,
        *,
        auto_punctuate: bool = False,
        strict_gost_letters: bool = True,
    ) -> list:
        """Вставить перечисление любого типа ListKind (внутри вызывает add_text)."""
        return add_list(
            self,
            items,
            kind=kind,
            auto_punctuate=auto_punctuate,
            strict_gost_letters=strict_gost_letters,
        )

    def add_dash_list(self, items: Sequence[TextContent], *, auto_punctuate: bool = False) -> list:
        """Вставить перечисление с тире (1-й уровень, отступ 1.25 см)."""
        return add_dash_list(self, items, auto_punctuate=auto_punctuate)

    def add_letter_list(
        self,
        items: Sequence[TextContent],
        *,
        auto_punctuate: bool = False,
        strict_gost_letters: bool = True,
    ) -> list:
        """Вставить буквенное перечисление а), б), в)... (1-й уровень, отступ 1.25 см)."""
        return add_letter_list(
            self,
            items,
            auto_punctuate=auto_punctuate,
            strict_gost_letters=strict_gost_letters,
        )

    def add_digit_list(self, items: Sequence[TextContent], *, auto_punctuate: bool = False) -> list:
        """Вставить обычное цифровое перечисление 1), 2), 3)... (1-й уровень, отступ 1.25 см)."""
        return add_digit_list(self, items, auto_punctuate=auto_punctuate)

    def add_nested_digit_list(self, items: Sequence[TextContent], *, auto_punctuate: bool = False) -> list:
        """Вставить вложенное цифровое перечисление 1), 2), 3)... (2-й уровень, отступ 1.75 см)."""
        return add_nested_digit_list(self, items, auto_punctuate=auto_punctuate)

    def add_bibliography(self, items: Sequence[TextContent]) -> list:
        """Вставить список использованных источников (1., 2., 3.)."""
        return add_bibliography(self, items)

    def add_toc(self, levels: str = "1-4", *, heading: str | None = "СОДЕРЖАНИЕ"):
        """Вставить автособираемое оглавление Word (TOC)."""
        return add_toc(self, levels=levels, heading=heading)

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

    def insert_text_before(self, anchor, content: TextContent, *, style: ParagraphStyle | str = ParagraphStyle.NORMAL, **kwargs: Any):
        """Вставить один абзац со стилем перед якорем."""
        return insert_text_before(self, anchor, content, style=style, **kwargs)

    def insert_text_after(self, anchor, content: TextContent, *, style: ParagraphStyle | str = ParagraphStyle.NORMAL, **kwargs: Any):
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
        preset: StandardPreset | str = StandardPreset.GOST_732_2017,
        **kwargs: Any,
    ) -> ConversionReport:
        """Перевести текущий документ в пресет GOST_732_2017 или VKR_DIK_2018 без потери контента."""
        return convert_to_preset(self, preset=preset, **kwargs)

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


def create_document(
    preset: StandardPreset | str | None = None,
    *,
    config: StyleConfig | None = None,
    toml_path: str | Path | None = None,
    **overrides: Any,
) -> GostDocument:
    """
    Создать новый настроенный документ Word (GostDocument) на базе StyleConfig,
    пресета стандарта (StandardPreset.GOST_732_2017 / VKR_DIK_2018) или config.toml.
    """
    if config is not None:
        cfg = config.with_overrides(**overrides) if overrides else config
    else:
        cfg = load_config(preset=preset, toml_path=toml_path, **overrides)
    return GostDocument(config=cfg)


def open_document(
    path: str | Path,
    *,
    preset: StandardPreset | str | None = None,
    config: StyleConfig | None = None,
    toml_path: str | Path | None = None,
    apply_preset: bool = False,
    convert_builtin_styles: bool = True,
    clear_direct_formatting: bool = True,
    restyle_tables: bool = False,
    update_headers: bool = True,
    **overrides: Any,
) -> GostDocument:
    """
    Безопасно открыть существующий документ (.docx или .dotx) для редактирования.

    По умолчанию (apply_preset=False) сохраняет все существующие стили, поля страницы,
    колонтитулы, списки и сноски исходного документа, лишь добавляя недостающие
    ГОСТ-стили для вставки новых элементов.

    При apply_preset=True переводит весь открытый документ в указанный пресет
    (по умолчанию StandardPreset.GOST_732_2017) без уничтожения содержимого.
    """
    from ..exporters.dotx_writer import open_raw_package

    raw_doc = open_raw_package(path)
    chosen_preset = preset if preset is not None else StandardPreset.GOST_732_2017
    if config is not None:
        cfg = config.with_overrides(**overrides) if overrides else config
    else:
        cfg = load_config(preset=chosen_preset, toml_path=toml_path, **overrides)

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
            chosen_preset,
            config=cfg,
            convert_builtin_styles=convert_builtin_styles,
            clear_direct_formatting=clear_direct_formatting,
            restyle_tables=restyle_tables,
            update_headers=update_headers,
        )

    return gdoc
