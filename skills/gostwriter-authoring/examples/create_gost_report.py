"""Пример создания отчёта о НИР по ГОСТ 7.32-2017: прямые Python-вызовы шапки и обычная GWML-строка."""

from __future__ import annotations

from pathlib import Path
import sys

from gostwriter import (
    ApprovalBlock,
    ExecutorEntry,
    ExecutorGroup,
    NirAbstractData,
    NirTitlePageData,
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
)


def _make_demo_chart():
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots(figsize=(6.0, 2.8), dpi=180)
    xs = [1, 2, 3, 4, 5]
    ys = [12, 19, 27, 41, 58]
    ax.plot(xs, ys, marker="o", linewidth=1.8, color="#1f4e79")
    ax.set_xlabel("Этап испытаний")
    ax.set_ylabel("Производительность, ед./с")
    ax.grid(True, linestyle="--", alpha=0.5)
    fig.tight_layout()
    return fig


def build_sample_gost_report(out_path: str | Path) -> Path:
    doc = create_document(StandardPreset.GOST_732_2017)

    title_data = NirTitlePageData(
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
    )

    executors_data = [
        ExecutorGroup(
            heading="Исполнители темы:",
            entries=[
                ExecutorEntry("Руководитель темы,\nканд. техн. наук", "И.И. Иванов", "(разделы 1, 2)"),
                ExecutorEntry("Младший научный сотрудник", "П.П. Петров", "(раздел 2, Приложение А)"),
            ],
        )
    ]

    abstract_data = NirAbstractData(
        pages=12,
        books=1,
        figures=1,
        tables=1,
        sources=2,
        appendices=1,
        keywords=["ГОСТ 7.32-2017", "OOXML", "НОРМОКОНТРОЛЬ", "ОТЧЕТ О НИР", "АВТОМАТИЗАЦИЯ"],
        paragraphs=[
            "Объектом исследования являются программные средства генерации технической документации.",
            "Цель работы — создание инструментария автоматического формирования отчетов по ГОСТ 7.32-2017.",
        ],
    )

    terms_data = [
        ("Нормоконтроль", "проверка оформления конструкторской и научной документации по стандартам"),
        ("Шаблон документа", "файл формата DOTX с настроенными полями, стилями и колонтитулами"),
    ]
    abbrs_data = [
        ("НИР", "научно-исследовательская работа"),
        ("OOXML", "Office Open XML"),
    ]

    formula_xml = (
        omml_sub(omml_run("K"), omml_run("эф", style_italic=False))
        + omml_run(" = ")
        + omml_frac(omml_sub(omml_run("T"), omml_run("0")), omml_sub(omml_run("T"), omml_run("1")))
    )
    chart_fig = _make_demo_chart()

    add_nir_title_page(doc, title_data)
    add_executors_list(doc, executors_data)
    add_nir_abstract(doc, abstract_data)
    doc.add_toc()
    add_nir_terms(doc, terms_data)
    add_nir_abbreviations(doc, abbrs_data)

    try:
        doc.write(
            """
            # ВВЕДЕНИЕ {unnumbered}

            В отчете представлены результаты разработки библиотеки форматирования документов.

            # Аналитический обзор и архитектура решения

            ## Требования к структуре перечислений

            Система поддерживает следующие уровни перечислений:

            - простое перечисление с дефисом
            - перечисление со строчными буквами

            а) подготовка XML-шаблона
            б) проверка допустимого алфавита букв

            1) инициализация конфигурации
            2) применение пресета ГОСТ 7.32-2017
              1) вложенный шаг внутри пункта с увеличенным отступом 1,75 см

            Модуль экспорта `gostwriter.exporters` поддерживает оба формата.<fn>Поддерживаются документы .docx и шаблоны .dotx согласно спецификации OOXML.</fn>

            # Расчетные модели и результаты испытаний

            ## Оценка производительности и расчетная модель

            <point>Оценка характеристик генератора приведена в таблице <ref tab:perf/> и формуле (<ref eq:k/>).</point>

            <table id=tab:perf title="Основные характеристики генератора" widths="55 35 75">
            Метрика              | Значение | Комментарий
            ===
            Скорость сборки      | 2,4 с    | Без вызова MS Word COM
            Ширина полосы набора | 165,0 мм | Поля 30/15/20/20 мм
            </table>

            <formula id=eq:k omml=@k_expr/>
            <where>
            T0 | время ручной верстки отчета, мин
            T1 | время автоматической генерации скриптом, мин
            </where>

            <point>Динамика пропускной способности по этапам испытаний показана на рисунке <ref fig:perf/>.</point>

            <figure id=fig:perf src=@chart width=130>Зависимость пропускной способности от этапа испытаний</figure>

            <note>Для сносок в пресете ГОСТ 7.32-2017 закрывающая скобка не добавляется.</note>

            <example>Вызов `create_document(StandardPreset.GOST_732_2017)`</example>

            <code caption="Листинг 1 -- Минимальный запуск">
            doc = create_document(StandardPreset.GOST_732_2017)
            doc.save("report.docx")
            </code>

            # ЗАКЛЮЧЕНИЕ {unnumbered}

            Поставленные задачи выполнены в полном объеме (см. приложение <ref app:a/>).

            # СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ {unnumbered}

            <sources>
            - ГОСТ 7.32-2017. Отчет о научно-исследовательской работе. Структура и правила оформления. -- М. : Стандартинформ, 2017. -- 28 с.
            - ISO/IEC 29500-1:2016. Information technology -- Document description and processing languages -- Office Open XML File Formats.
            </sources>

            <appendix id=app:a status=справочное>Пример программной конфигурации</appendix>

            Параметры пресета хранятся в структуре DocConfig.
            """,
            k_expr=formula_xml,
            chart=chart_fig,
        )
        return doc.save(out_path)
    finally:
        import matplotlib.pyplot as plt

        plt.close(chart_fig)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("sample_gost_report.docx")
    saved = build_sample_gost_report(target)
    print(f"Saved GOST 7.32-2017 report: {saved}")
