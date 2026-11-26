"""Deterministic golden cases: a "kitchen sink" document exercising the public authoring API.

Every case receives an explicit ``DocConfig`` built via ``presets`` (never relies on any
config file) and produces the raw bytes of a .docx / .dotx package.  Word COM helpers are
never called.

Public registries:
    CASES         name -> callable() -> bytes
"""

from __future__ import annotations

import struct
import tempfile
import zlib
from pathlib import Path
from typing import Callable

from docx.enum.text import WD_ALIGN_PARAGRAPH

from gostwriter import (
    AppendixStatus,
    ApprovalBlock,
    CharacterStyle,
    DashStyle,
    ExecutorEntry,
    ExecutorGroup,
    GostDocument,
    ListItem,
    ListKind,
    NestedListIndentMode,
    NirAbstractData,
    NirTitlePageData,
    ParagraphStyle,
    Span,
    SupervisorEntry,
    add_executors_list,
    add_explication,
    add_nir_abbreviations,
    add_nir_abstract,
    add_nir_combined_terms_and_abbreviations,
    add_nir_terms,
    add_nir_title_page,
    build_dotx_template,
    create_document,
    omml_delim,
    omml_eqarr,
    omml_frac,
    omml_nary,
    omml_rad,
    omml_run,
    omml_sub,
    omml_sub_sup,
    omml_sup,
    open_document,
)
from gostwriter.config import Basics, DocConfig, presets

# ---------------------------------------------------------------------------
# Tiny deterministic PNG (8x8 gray gradient), no external deps
# ---------------------------------------------------------------------------


def make_png_bytes() -> bytes:
    width = height = 8

    def chunk(tag: bytes, data: bytes) -> bytes:
        body = tag + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)

    raw = b"".join(b"\x00" + bytes((x * 32 + y * 4) & 0xFF for x in range(width)) for y in range(height))
    ihdr = struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0)  # 8-bit grayscale
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw, 9))
        + chunk(b"IEND", b"")
    )


# ---------------------------------------------------------------------------
# Kitchen sink
# ---------------------------------------------------------------------------

_W = WD_ALIGN_PARAGRAPH


def _formula_samples() -> list[str]:
    r = omml_run
    return [
        omml_sub(r("K"), r("эф", style_italic=False)) + r(" = ") + omml_frac(omml_sub(r("T"), r("0")), omml_sub(r("T"), r("1"))),
        omml_sup(r("x"), r("2")) + r(" + ") + omml_rad(r("y")) + r(" = ") + omml_delim(r("a") + r(" + ") + r("b"), "[", "]"),
        omml_nary("∑", r("i=1"), r("n"), omml_sub_sup(r("x"), r("i"), r("2"))),
        omml_eqarr([r("a = 1"), r("b = 2"), omml_delim(r("c"), "{", "}") + r(" = 3")]),
    ]


def build_kitchen_sink(cfg: DocConfig, workdir: Path | None = None) -> GostDocument:
    """Build a document exercising every public authoring API (deterministic content)."""
    own_tmp = None
    if workdir is None:
        own_tmp = tempfile.TemporaryDirectory()
        workdir = Path(own_tmp.name)
    try:
        return _build(cfg, workdir)
    finally:
        if own_tmp is not None:
            own_tmp.cleanup()


def _build(cfg: DocConfig, workdir: Path) -> GostDocument:
    doc = create_document(config=cfg)
    img = workdir / "golden_pixel.png"
    img.write_bytes(make_png_bytes())

    # --- NIR front matter ---------------------------------------------------
    add_nir_title_page(
        doc,
        NirTitlePageData(
            ministry=("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ", "РОССИЙСКОЙ ФЕДЕРАЦИИ"),
            org_full_name="Федеральное государственное бюджетное учреждение науки «Институт прикладных систем»",
            org_short_name="ФГБУН ИПС",
            udk="004.42",
            nioktr_reg="125010100001-2",
            ikrbs_reg="225010100009-8",
            agreed_by=ApprovalBlock(
                label="Согласовано",
                position_lines=("Заместитель директора", "канд. техн. наук"),
                signer_name="Б.Б. Борисов",
            ),
            approved_by=ApprovalBlock(
                label="УТВЕРЖДАЮ",
                position_lines=("Директор ФГБУН ИПС", "д-р техн. наук, профессор"),
                signer_name="А.А. Александров",
                date_str="«01» сентября 2026 г.",
                signature_placeholder="_________",
            ),
            nir_title="ИССЛЕДОВАНИЕ МЕТОДОВ АВТОМАТИЗАЦИИ СБОРКИ ТЕХНИЧЕСКОЙ ДОКУМЕНТАЦИИ",
            report_title="Разработка программного ядра нормоконтроля отчетов о НИР",
            report_kind="промежуточный",
            stage_number="Этап 2",
            program_cipher="Шифр: 2026-ПРГ-01",
            book_number=2,
            book_subtitle="Приложения",
            supervisors=[
                SupervisorEntry("Руководитель НИР,\nканд. техн. наук, доцент", "И.И. Иванов", signature_caption="подпись, дата"),
                SupervisorEntry("Научный консультант", "П.П. Петров"),
                SupervisorEntry("Исполнитель 1", "С.С. Сидоров", signature_line="__________", signature_caption="подпись"),
                SupervisorEntry("Исполнитель 2", "Т.Т. Тихонов"),
                SupervisorEntry("Исполнитель 3 (переносится на продолжение)", "У.У. Ушаков", signature_caption="подпись, дата"),
            ],
            place="Москва",
            year=2026,
        ),
    )
    add_executors_list(
        doc,
        [
            ExecutorGroup(
                heading="Исполнители темы:",
                entries=[
                    ExecutorEntry("Руководитель темы,\nканд. техн. наук", "И.И. Иванов", "(разделы 1, 2)"),
                    ExecutorEntry("Младший научный сотрудник", "П.П. Петров", "раздел 2, Приложение А", signature_caption=""),
                ],
            ),
            ExecutorEntry("Лаборант", "Н.Н. Николаев"),
            ExecutorGroup(heading="Пустая группа:", entries=[]),
        ],
    )
    add_executors_list(
        doc,
        [ExecutorEntry("Эксперт", "Е.Е. Егоров", "(раздел 3)")],
        heading="СПИСОК ИСПОЛНИТЕЛЕЙ (В ОГЛАВЛЕНИИ)",
        in_toc=True,
    )
    add_nir_abstract(
        doc,
        NirAbstractData(
            pages=12, books=1, figures=2, tables=3, sources=4, appendices=5,
            keywords=["ГОСТ 7.32-2017", "ooxml", "нормоконтроль.", "отчет о НИР", "автоматизация"],
            paragraphs=[
                "Объектом исследования являются программные средства генерации технической документации.",
                "Цель работы — создание инструментария автоматического формирования отчетов.",
            ],
        ),
    )
    add_nir_abstract(
        doc,
        NirAbstractData(keywords=["один", "два"], paragraphs=["Короткий реферат."], stats_line="Отчет 5 с., 1 рис."),
        heading="РЕФЕРАТ (ВАРИАНТ 2)",
        in_toc=True,
    )

    # --- TOC ----------------------------------------------------------------
    doc.add_toc()
    doc.add_toc(levels="1-2", heading=None)

    # --- NIR terms / abbreviations -----------------------------------------
    terms = [
        ("Шаблон документа", "файл формата DOTX с настроенными полями, стилями и колонтитулами."),
        ("Нормоконтроль", "проверка оформления документации по стандартам;"),
    ]
    abbrs = [("НИР", "научно-исследовательская работа"), ("OOXML", "Office Open XML,")]
    add_nir_terms(doc, terms)
    add_nir_terms(doc, terms, as_table=True, heading="ТЕРМИНЫ (ТАБЛИЦА)", sort_alphabetically=False, in_toc=False)
    add_nir_abbreviations(doc, abbrs)
    add_nir_combined_terms_and_abbreviations(doc, terms, abbrs)

    # --- Headings -----------------------------------------------------------
    doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)
    doc.add_text("Вводный абзац обычным текстом.")
    doc.add_heading("Заголовок вне оглавления", level=1, numbered=False, in_toc=False)
    doc.add_text("Абзац после заголовка вне оглавления.")
    for lvl in range(1, 10):
        doc.add_heading(f"Заголовок уровня {lvl}", level=lvl)
    doc.add_point("Пункт без заголовка с обычным текстом пункта.")
    doc.add_heading("Заголовок раздела два", level=1)
    doc.add_heading("Подраздел 2.1", level=2)
    try:
        doc.add_heading("Неверный уровень", level=10)
    except ValueError:
        pass

    # --- Text, Spans, paragraph overrides ----------------------------------
    doc.add_text("Простой текст абзаца со стилем Normal.")
    doc.add_text("Абзац без отступа.", style=ParagraphStyle.NO_INDENT)
    spans = [
        "Обычный ",
        Span("жирный", bold=True),
        " ",
        Span("курсив", italic=True),
        " ",
        Span("подчёркнутый", underline=True),
        " ",
        Span("верхний", sup=True),
        Span("нижний", sub=True),
        " ",
        Span("разрядка", spaced_twips=30),
        " ",
        Span("капс", all_caps=True),
        " ",
        Span("шрифт", font_name="Arial", size_pt=11.5),
        " ",
        Span("код", style=CharacterStyle.INLINE_CODE),
        " ",
        Span("разреженный", style=CharacterStyle.LETTER_SPACED),
        " ",
        Span("термин", style=CharacterStyle.TERM_BOLD),
        " ",
        ("кортеж", {"bold": True, "italic": True, "size_pt": 13}),
        ".",
    ]
    p_spans = doc.add_text(spans)
    doc.add_text(Span("Единственный Span целиком", bold=True))
    p_over = doc.add_text(
        "Абзац со всеми переопределениями.",
        align=_W.RIGHT,
        space_before_pt=7,
        space_after_pt=9,
        first_line_cm=0.5,
        left_indent_cm=1.0,
        right_indent_cm=0.75,
        line_spacing=1.15,
        keep_with_next=True,
        suppress_hyphens=True,
    )
    doc.add_text("Абзац с выключенным keep_with_next и suppress_hyphens=False.", keep_with_next=False, suppress_hyphens=False, align=_W.CENTER)
    doc.add_text("Абзац выровнен по ширине.", align=_W.JUSTIFY)
    doc.add_text("Абзац с явным num_id=0.", num_id=0)
    doc.add_text("Пустой абзац ниже:")
    doc.add_text("")

    # --- Footnotes ----------------------------------------------------------
    doc.add_footnote(p_spans, "Первая сноска со стандартной отметкой.")
    doc.add_footnote(p_over, "Сноска с пользовательской отметкой.", mark="*")
    doc.add_footnote(p_spans, "Вторая сноска к тому же абзацу.")

    # --- Lists --------------------------------------------------------------
    doc.add_text("Перечисления:")
    doc.add_dash_list(["первый элемент", "второй элемент", "третий элемент"])
    doc.add_dash_list(["элемент, с запятой", "элемент (в скобках)", "число 1,25 и диапазон 5–10"])
    doc.add_dash_list(["первый элемент;", "второй элемент,", "третий элемент."])
    doc.add_dash_list(["без авто", "пунктуации"], auto_punctuate=False)
    doc.add_dash_list(["явный", "разделитель", "и конец"], punct_separator=";")
    doc.add_letter_list(["подготовка шаблона", "проверка алфавита"])
    doc.add_letter_list([f"элемент буквенного списка {i}" for i in range(1, 13)])  # skips ё, й
    doc.add_letter_list([f"элемент {i}" for i in range(1, 27)])  # > 25 -> digit fallback
    doc.add_letter_list([f"нестрогий {i}" for i in range(1, 12)], strict_gost_letters=False)
    doc.add_letter_list(["один", "два"], punct_separator=";")
    doc.add_digit_list(["инициализация", "применение пресета", "сохранение"])
    doc.add_digit_list(["второй уровень 1", "второй уровень 2"], level=1)
    doc.add_list(["список", "по умолчанию"])
    doc.add_list(["A", "B"], kind=ListKind.LETTER, punct_end="!")
    doc.add_list(["раз", "два"], kind=ListKind.DIGIT, level=2, punct_separator=",")
    doc.add_list(
        [
            "верхний без детей",
            ListItem(
                "верхний с детьми",
                [
                    "ребёнок цифровой 1",
                    ListItem("ребёнок с внуками", ["внук а", "внук б"], kind=ListKind.LETTER),
                    [Span("ребёнок", bold=True), " Span"],
                ],
            ),
            ListItem("буквенные дети", ["буква 1", "буква 2"], kind=ListKind.LETTER),
            ListItem("тире-дети", ["тире 1", "тире 2"], kind=ListKind.DASH),
            "последний верхний",
        ],
        kind=ListKind.DASH,
    )
    doc.add_list(
        [ListItem("цифровой с вложением", ["вложенный раз", "вложенный два"]), "хвост"],
        kind=ListKind.DIGIT,
        auto_punctuate=False,
    )
    doc.add_bibliography(
        [
            "ГОСТ 7.32-2017. Отчет о научно-исследовательской работе. — М. : Стандартинформ, 2017. — 28 с.",
            [Span("ISO/IEC 29500-1:2016", italic=True), ". Office Open XML File Formats."],
        ]
    )
    doc.add_bibliography(["Источник уровня 1"], level=1)
    assert doc.add_list([]) == []

    # --- Tables -------------------------------------------------------------
    doc.add_text("Таблицы:")
    doc.add_table([["Метрика", "Значение"]], [["Скорость", "2,4 с"], ["Ширина", "165 мм"]], [60.0, 60.0])
    doc.add_table(
        [["Метрика", "Значение", "Комментарий"]],
        [["Скорость сборки", "2,4 с", "Без COM"], ["Ширина полосы", "165,0 мм", "Поля 30/15/20/20"]],
        [55.0, 35.0, 60.0],
        caption_num="1",
        caption_title="Основные характеристики генератора",
        col_aligns=[_W.LEFT, _W.CENTER, _W.RIGHT],
    )
    doc.add_table(
        [["А", "Б"]],
        [["1", "2"]],
        [40.0, 40.0],
        caption_num="2",
    )
    doc.add_table(
        [["А", "Б"]],
        [["3", "4"]],
        [40.0, 40.0],
        continuation_label="Продолжение таблицы 2",
        unit_right="в миллиметрах",
        no_bottom_border=True,
    )
    doc.add_table(
        [["Группа", "", "Итого"], ["Подгруппа 1", "Подгруппа 2", ""]],
        [["a", "b", "c"], ["d", "e", "f"], ["g", "h", "i"]],
        [50.0, 50.0, 40.0],
        caption_num="3",
        caption_title="Многострочная шапка с объединением",
        header_merges=[(0, 0, 0, 1), (0, 2, 1, 2)],
        header_rows_count=2,
        double_split_after_col=1,
        no_inner_h=True,
        footer_notes=["Примечание 1 — первое.", [Span("Примечание 2", italic=True), " — второе."]],
        add_trailing_spacer=False,
    )
    doc.add_table(
        [["X", "Y"]],
        [["1", "2"], ["3", "4"]],
        [30.0, 30.0],
        no_bottom_border=True,
        no_inner_h=True,
        footer_notes=["Единственное примечание."],
        unit_right="шт.",
        caption_num="4",
        caption_title="Без нижней границы",
    )
    doc.add_table([["Только шапка"]], [], [50.0], add_trailing_spacer=False)
    doc.add_text("Абзац после таблицы без разделителя.")
    # legacy alias
    from gostwriter import add_gost_table

    add_gost_table(doc, [["Alias", "Table"]], [["1", "2"]], [40.0, 40.0], caption_num="5")

    # --- Figures ------------------------------------------------------------
    doc.add_figure(img, "Простой рисунок", number="1")
    doc.add_figure(
        img,
        "Рисунок с легендой и примечанием",
        number="2",
        width_mm=60.0,
        legend_runs=["1 — линия; ", Span("2", bold=True), " — точки"],
        note_text="Примечание к рисунку.",
    )
    doc.add_figure(img, [Span("Подпись", bold=True), " составная без номера"], width_mm=30.0)
    doc.add_figure(img, "Рисунок без номера")

    # --- Formulas & explications -------------------------------------------
    f = _formula_samples()
    doc.add_formula(f[0], number_str="1", explication=[("T0", "время ручной верстки отчета, мин"), ("T1", "время автоматической генерации, мин.")])
    doc.add_formula(
        f[1],
        number_str="2",
        punct=";",
        explication=[
            (Span("x", italic=True), "первая переменная"),
            ([Span("y", italic=True), Span("max", sub=True)], "максимальное значение величины, имеющее довольно длинное описание для переноса"),
            ("Длинный символ", "описание длинного символа"),
        ],
    )
    doc.add_formula(f[2])
    doc.add_formula(f[3], number_str="3", punct=".")
    add_explication(doc, [("a", "короткий"), ("bb", "двухсимвольный"), ("Длинное обозначение", "очень длинное обозначение")])
    doc.add_explication([("S", "площадь, м²;")])
    assert add_explication(doc, []) == []

    # --- Blocks -------------------------------------------------------------
    doc.add_note("Одиночное примечание.")
    doc.add_note([Span("Примечание", italic=True), " с Span."])
    doc.add_note(["Первое примечание.", "Второе примечание.", [Span("Третье", bold=True), " с Span."]])
    doc.add_example("Одиночный пример.")
    doc.add_example(["Пример ", Span("create_document()", style=CharacterStyle.INLINE_CODE)])
    doc.add_example(["Первый пример.", "Второй пример."])
    doc.add_code_block(["doc = create_document()", "", 'doc.save("report.docx")'])
    doc.add_code_block(["print('hello')"], caption="Листинг 1 — Минимальный пример")

    def _callout(cell, raw_doc):
        cell.add_paragraph("Содержимое выноски.")
        cell.add_paragraph("Вторая строка выноски.")

    doc.add_callout_box("Заголовок выноски", _callout)
    doc.add_callout_box("Узкая выноска", _callout, width_mm=80.0)

    # --- Back matter --------------------------------------------------------
    doc.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False, in_toc=True)
    doc.add_text("Поставленные задачи выполнены.")
    doc.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1, numbered=False, in_toc=True)
    doc.add_bibliography(["Первый источник.", "Второй источник."])
    for code, status in (
        ("А", AppendixStatus.MANDATORY),
        ("Б", AppendixStatus.RECOMMENDED),
        ("В", AppendixStatus.INFORMATIVE),
        ("Г", "произвольный статус"),
    ):
        doc.add_appendix_heading(code, status, f"Заголовок приложения {code}")
        doc.add_text(f"Содержимое приложения {code}.")

    return doc


# ---------------------------------------------------------------------------
# Configs
# ---------------------------------------------------------------------------


def cfg_gost() -> DocConfig:
    return presets.gost_732_2017()


def cfg_vkr() -> DocConfig:
    return presets.vkr_dik_2018()


def cfg_gost_overrides() -> DocConfig:
    return presets.gost_732_2017(
        Basics(dash=DashStyle.EN_DASH, nested_list_mode=NestedListIndentMode.STAIRCASE),
        amendment_right_10mm=True,
    )


def cfg_vkr_overrides() -> DocConfig:
    cfg = presets.vkr_dik_2018(Basics(dash=DashStyle.EN_DASH, nested_list_mode=NestedListIndentMode.STAIRCASE))
    assert cfg.header_footer.doc_code is not None
    cfg.header_footer.doc_code.text = "12345.ДП26.000 81"
    return cfg


# ---------------------------------------------------------------------------
# Case runners (each returns raw package bytes)
# ---------------------------------------------------------------------------


def _kitchen_sink_bytes(cfg: DocConfig) -> bytes:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        doc = build_kitchen_sink(cfg, tmp_path)
        out = tmp_path / "out.docx"
        doc.save(out)
        return out.read_bytes()


def _dotx_bytes(cfg: DocConfig) -> bytes:
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "template.dotx"
        build_dotx_template(out, config=cfg)
        return out.read_bytes()


def _convert_bytes(src_cfg: DocConfig, target_cfg: DocConfig) -> bytes:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "src.docx"
        build_kitchen_sink(src_cfg, tmp_path).save(src)
        gdoc = open_document(
            src,
            config=target_cfg,
            apply_preset=True,
            restyle_tables=True,
        )
        out = tmp_path / "converted.docx"
        gdoc.save(out)
        return out.read_bytes()


def _open_nondestructive_bytes(cfg: DocConfig) -> bytes:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        src = tmp_path / "src.docx"
        build_kitchen_sink(cfg, tmp_path).save(src)
        gdoc = open_document(src, config=cfg, apply_preset=False)
        gdoc.add_heading("Добавленный заголовок", level=1)
        gdoc.add_text("Добавленный абзац после открытия документа.")
        gdoc.add_dash_list(["добавленный раз", "добавленный два"])
        out = tmp_path / "opened.docx"
        gdoc.save(out)
        return out.read_bytes()


CASES: dict[str, Callable[[], bytes]] = {
    "gost_kitchen_sink": lambda: _kitchen_sink_bytes(cfg_gost()),
    "vkr_kitchen_sink": lambda: _kitchen_sink_bytes(cfg_vkr()),
    "gost_overrides": lambda: _kitchen_sink_bytes(cfg_gost_overrides()),
    "vkr_overrides": lambda: _kitchen_sink_bytes(cfg_vkr_overrides()),
    "gost_dotx": lambda: _dotx_bytes(cfg_gost()),
    "vkr_dotx": lambda: _dotx_bytes(cfg_vkr()),
    "vkr_to_gost_convert": lambda: _convert_bytes(cfg_vkr(), cfg_gost()),
    "gost_to_vkr_convert": lambda: _convert_bytes(cfg_gost(), cfg_vkr()),
    "open_nondestructive": lambda: _open_nondestructive_bytes(cfg_gost()),
}
