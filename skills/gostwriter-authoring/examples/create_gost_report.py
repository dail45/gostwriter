"""Пример создания отчёта о НИР по ГОСТ 7.32-2017 (стандарт по умолчанию)."""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

from gostwriter import (
    AppendixStatus,
    ApprovalBlock,
    CharacterStyle,
    ExecutorEntry,
    ExecutorGroup,
    NirAbstractData,
    NirTitlePageData,
    ListItem,
    Span,
    StandardPreset,
    SupervisorEntry,
    add_executors_list,
    add_nir_abbreviations,
    add_nir_abstract,
    add_nir_terms,
    add_nir_title_page,
    create_document,
    omml_frac,
    omml_run,
    omml_sub,
    validate_appendix_code,
)


def _generate_demo_chart(png_path: Path) -> None:
    import matplotlib.pyplot as plt

    plt.figure(figsize=(6.0, 2.8), dpi=180)
    xs = [1, 2, 3, 4, 5]
    ys = [12, 19, 27, 41, 58]
    plt.plot(xs, ys, marker="o", linewidth=1.8, color="#1f4e79")
    plt.xlabel("Этап испытаний")
    plt.ylabel("Производительность, ед./с")
    plt.grid(True, linestyle="--", alpha=0.5)
    plt.tight_layout()
    plt.savefig(png_path)
    plt.close()


def build_sample_gost_report(out_path: str | Path) -> Path:
    doc = create_document(StandardPreset.GOST_732_2017)

    # 1. Титульный лист по ГОСТ 7.32-2017 (Приложение А)
    add_nir_title_page(
        doc,
        NirTitlePageData(
            ministry=("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ", "РОССИЙСКОЙ ФЕДЕРАЦИИ"),
            org_full_name="Федеральное государственное бюджетное учреждение науки «Институт прикладных систем»",
            org_short_name="(ФГБУН ИПС)",
            udk="004.42",
            nioktr_reg="125010100001-2",
            ikrbs_reg="225010100009-8",
            approved_by=ApprovalBlock(
                label="УТВЕРЖДАЮ",
                position_lines=("Директор ФГБУН ИПС", "д-р техн. наук, профессор"),
                signer_name="А.А. Александров",
            ),
            nir_title="ИССЛЕДОВАНИЕ МЕТОДОВ АВТОМАТИЗАЦИИ СБОРКИ ТЕХНИЧЕСКОЙ ДОКУМЕНТАЦИИ",
            report_title="Разработка программного ядра нормоконтроля отчетов о НИР",
            report_kind="заключительный",
            supervisors=[
                SupervisorEntry(
                    role_and_title="Руководитель НИР,\nканд. техн. наук, доцент",
                    name="И.И. Иванов",
                    signature_caption="подпись, дата",
                ),
            ],
            place="Москва",
            year=2026,
        ),
    )

    # 2. Список исполнителей (вне оглавления по п. 5.2 / табл. Содержания)
    add_executors_list(
        doc,
        [
            ExecutorGroup(
                heading="Исполнители темы:",
                entries=[
                    ExecutorEntry("Руководитель темы,\nканд. техн. наук", "И.И. Иванов", "(разделы 1, 2)"),
                    ExecutorEntry("Младший научный сотрудник", "П.П. Петров", "(раздел 2, Приложение А)"),
                ],
            )
        ],
    )

    # 3. Реферат (вне оглавления по п. 5.3)
    add_nir_abstract(
        doc,
        NirAbstractData(
            pages=12,
            books=1,
            figures=1,
            tables=1,
            sources=2,
            appendices=1,
            keywords=["ГОСТ 7.32-2017", "ООXML", "НОРМОКОНТРОЛЬ", "ОТЧЕТ О НИР", "АВТОМАТИЗАЦИЯ"],
            paragraphs=[
                "Объектом исследования являются программные средства генерации технической документации.",
                "Цель работы — создание инструментария автоматического формирования отчетов по ГОСТ 7.32-2017.",
            ],
        ),
    )

    # 4. Содержание (поле TOC Word)
    doc.add_toc()

    # 5. Структурные элементы (без номера, в оглавлении)
    add_nir_terms(
        doc,
        [
            ("Нормоконтроль", "проверка оформления конструкторской и научной документации по стандартам"),
            ("Шаблон документа", "файл формата DOTX с настроенными полями, стилями и колонтитулами"),
        ],
    )
    add_nir_abbreviations(
        doc,
        [
            ("НИР", "научно-исследовательская работа"),
            ("OOXML", "Office Open XML"),
        ],
    )

    doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)
    doc.add_text("В отчете представлены результаты разработки библиотеки форматирования документов.")

    # 6. Основная часть (нумерованные разделы, перечисления, таблица, формула, рисунок)
    doc.add_heading("1 Аналитический обзор и архитектура решения", level=1)
    doc.add_heading("1.1 Требования к структуре перечислений", level=2)
    doc.add_text("Система поддерживает следующие уровни перечислений:")
    # Пунктуация расставляется автоматически (auto_punctuate=True по умолчанию)
    doc.add_dash_list(["простое перечисление с дефисом", "перечисление со строчными буквами"])
    doc.add_letter_list(["подготовка XML-шаблона", "проверка допустимого алфавита букв"])
    doc.add_digit_list([
        "инициализация конфигурации",
        ListItem("применение пресета ГОСТ 7.32-2017", ["вложенный шаг внутри пункта с увеличенным отступом 1,75 см"]),
    ])

    p_fn = doc.add_text(
        ["Модуль экспорта ", Span("gostwriter.exporters", style=CharacterStyle.INLINE_CODE), " поддерживает оба формата."]
    )
    doc.add_footnote(p_fn, "Поддерживаются документы .docx и шаблоны .dotx согласно спецификации OOXML.")

    doc.add_heading("2 Расчетные модели и результаты испытаний", level=1)
    doc.add_point("2.1 Оценка производительности приведена в таблице 1 и на рисунке 1.")

    # Сумма ширин столбцов <= body_width_mm (165.0 мм для ГОСТ 7.32-2017)
    doc.add_table(
        [["Метрика", "Значение", "Комментарий"]],
        [
            ["Скорость сборки", "2,4 с", "Без вызова MS Word COM"],
            ["Ширина полосы набора", "165,0 мм", "Поля 30/15/20/20 мм"],
        ],
        [55.0, 35.0, 75.0],
        caption_num="1",
        caption_title="Основные характеристики генератора",
    )

    # Формула с автоматической экспликацией ("где ...")
    formula_xml = (
        omml_sub(omml_run("K"), omml_run("эф", style_italic=False))
        + omml_run(" = ")
        + omml_frac(omml_sub(omml_run("T"), omml_run("0")), omml_sub(omml_run("T"), omml_run("1")))
    )
    doc.add_formula(
        formula_xml,
        number_str="1",
        explication=[
            ("T0", "время ручной верстки отчета, мин"),
            ("T1", "время автоматической генерации скриптом, мин"),
        ],
    )

    with tempfile.TemporaryDirectory() as tmp:
        chart_path = Path(tmp) / "perf_chart.png"
        _generate_demo_chart(chart_path)
        doc.add_figure(
            chart_path,
            "Зависимость пропускной способности от этапа испытаний",
            number="1",
            width_mm=130.0,
        )

    doc.add_note("Для сносок в пресете ГОСТ 7.32-2017 закрывающая скобка не добавляется.")
    doc.add_example(["Вызов ", Span("create_document(StandardPreset.GOST_732_2017)", style=CharacterStyle.INLINE_CODE)])
    doc.add_code_block(["doc = create_document(StandardPreset.GOST_732_2017)", 'doc.save("report.docx")'], caption="Листинг 1 — Минимальный запуск")

    # 7. Заключение и библиография
    doc.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False, in_toc=True)
    doc.add_text("Поставленные задачи выполнены в полном объеме.")

    doc.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1, numbered=False, in_toc=True)
    doc.add_bibliography(
        [
            "ГОСТ 7.32-2017. Отчет о научно-исследовательской работе. Структура и правила оформления. — М. : Стандартинформ, 2017. — 28 с.",
            "ISO/IEC 29500-1:2016. Information technology — Document description and processing languages — Office Open XML File Formats.",
        ]
    )

    # 8. Приложение (с валидацией кода по п. 6.17.4)
    app_code = validate_appendix_code("А")
    doc.add_appendix_heading(app_code, AppendixStatus.INFORMATIVE, "Пример программной конфигурации")
    doc.add_text("Параметры пресета хранятся в структуре DocConfig.")

    return doc.save(out_path)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("sample_gost_report.docx")
    saved = build_sample_gost_report(target)
    print(f"Saved GOST 7.32-2017 report: {saved}")
