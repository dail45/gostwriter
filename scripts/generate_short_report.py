"""Генерация краткого научно-технического отчёта на 3 страницы по ГОСТ 7.32-2017 с использованием GostWriter."""

from __future__ import annotations

import tempfile
from pathlib import Path

import matplotlib.pyplot as plt
from gostwriter import (
    CharacterStyle,
    ParagraphStyle,
    Span,
    StandardPreset,
    add_bibliography,
    add_code_block,
    add_dash_list,
    add_figure,
    add_formula,
    add_heading,
    add_note,
    add_table,
    add_text,
    create_document,
    omml_frac,
    omml_run,
    omml_sub,
    update_and_export_pdf,
)


def build_short_report(
    out_docx: str | Path = "docs/output/Краткий_отчет_сетевые_очереди_ГОСТ_7.32-2017.docx",
    out_pdf: str | Path | None = "docs/output/Краткий_отчет_сетевые_очереди_ГОСТ_7.32-2017.pdf",
) -> Path:
    """Создать краткий отчёт на 3 страницы строго по правилам типографики ГОСТ 7.32-2017."""
    doc = create_document(StandardPreset.GOST_732_2017)

    # 1. Заголовочная часть документа
    h_title = add_text(
        doc,
        "ИССЛЕДОВАНИЕ МЕТОДОВ АКТИВНОГО УПРАВЛЕНИЯ ОЧЕРЕДЯМИ В СЕТЕВЫХ СИСТЕМАХ",
        style=ParagraphStyle.HEADING_UNNUMBERED,
    )
    h_title.paragraph_format.page_break_before = False

    p_sub = add_text(doc, "Краткий научно-технический отчет", style=ParagraphStyle.NO_INDENT, align=1)
    p_sub.runs[0].font.italic = True

    # 2. Введение
    add_heading(doc, "Введение", level=2)
    p_intro = doc.add_text(
        "В современных высоконагруженных сетях связи ключевым фактором снижения качества обслуживания выступает "
        "проблема избыточной буферизации (Bufferbloat) [1]. При традиционной дисциплине FIFO существенно возрастает "
        "задержка кругового обращения (RTT) пакетов. Цель настоящей работы — анализ современных механизмов активного "
        "управления очередями (AQM) и экспериментальная оценка алгоритма контролируемой задержки CoDel."
    )
    doc.add_footnote(
        p_intro,
        "Исследование выполнено при поддержке гранта в области современных сетевых протоколов.",
    )

    # 3. Раздел 1: Теоретическая модель
    add_heading(doc, "1 Теоретическая модель задержки в очереди", level=2)
    doc.add_text(
        "Рассмотрим сетевой коммутатор как систему массового обслуживания M/M/1. "
        "Среднее время нахождения пакета в буфере определяется по формуле (1):"
    )

    # OMML формула с экспликацией ("где ...")
    f_xml = (
        omml_sub(omml_run("W"), omml_run("ож", style_italic=False))
        + omml_run(" = ")
        + omml_frac(
            omml_run("λ"),
            omml_run("μ") + omml_run(" · (") + omml_run("μ") + omml_run(" − ") + omml_run("λ") + omml_run(")"),
        )
    )
    doc.add_formula(
        f_xml,
        number_str="1",
        explication=[
            ("Wож", "среднее время ожидания пакета в буфере очереди, с"),
            ("λ", "интенсивность поступления пакетов в сетевой интерфейс, 1/с"),
            ("μ", "интенсивность обработки пакетов сетевым адаптером, 1/с"),
        ],
    )

    doc.add_text("Преимущества алгоритмов AQM перед классическим сбросом DropTail:")
    doc.add_dash_list(
        [
            "контроль задержки пребывания пакетов в буфере вместо контроля его геометрической длины",
            "предотвращение глобальной синхронизации конкурирующих потоков TCP",
            "удержание устойчивого низкого джиттера при пиковой нагрузке канала связи",
        ],
        auto_punctuate=True,
    )

    # 4. Раздел 2: Экспериментальные результаты
    add_heading(doc, "2 Результаты экспериментального моделирования", level=2)
    doc.add_text("Сравнительные характеристики исследованных дисциплин обслуживания представлены в таблице 1.")

    # Сумма ширин колонок: 40 + 45 + 45 + 35 = 165.0 мм (строго в полосу набора ГОСТ 7.32-2017)
    doc.add_table(
        [["Алгоритм", "Тип сброса", "Средняя задержка, мс", "Джиттер, %"]],
        [
            ["FIFO (DropTail)", "По переполнению", "342,4", "28,6"],
            ["RED", "Вероятностный", "87,1", "14,2"],
            ["CoDel", "По времени задержки", "18,5", "4,1"],
            ["FQ-CoDel", "Попотоковый гибридный", "9,3", "1,8"],
        ],
        [40.0, 45.0, 45.0, 35.0],
        caption_num="1",
        caption_title="Характеристики дисциплин обслуживания очередей",
    )

    # Вставка графика matplotlib
    with tempfile.TemporaryDirectory() as tmp:
        p_img = Path(tmp) / "chart.png"
        plt.figure(figsize=(6.0, 2.5), dpi=200)
        plt.rcParams["font.family"] = "DejaVu Sans"
        plt.plot([10, 30, 50, 70, 90], [2, 10, 35, 110, 420], "s-", color="#c00000", label="FIFO (DropTail)")
        plt.plot([10, 30, 50, 70, 90], [2, 4, 8, 16, 28], "o-", color="#1f4e79", label="CoDel (AQM)")
        plt.xlabel("Нагрузка канала, %", fontsize=9)
        plt.ylabel("Задержка RTT, мс", fontsize=9)
        plt.grid(True, linestyle="--", alpha=0.5)
        plt.legend(fontsize=9)
        plt.tight_layout()
        plt.savefig(p_img)
        plt.close()

        doc.add_figure(
            p_img,
            "Зависимость задержки RTT от сетевой нагрузки",
            number="1",
            width_mm=130.0,
        )

    doc.add_note(
        "В алгоритме CoDel сброс пакетов активируется только при устойчивом превышении порогового значения "
        "target (5 мс) в течение контрольного интервала interval (100 мс)."
    )

    doc.add_text(
        [
            "Пример инициализации дисциплины ",
            Span("fq_codel", style=CharacterStyle.INLINE_CODE),
            " на интерфейсе Linux приведён в листинге 1.",
        ]
    )

    doc.add_code_block(
        [
            "# Конфигурация FQ-CoDel на сетевом интерфейсе Linux через утилиту tc",
            "sudo tc qdisc replace dev eth0 root fq_codel target 5ms interval 100ms",
            "tc -s qdisc show dev eth0",
        ],
        caption="Листинг 1 — Команда инициализации FQ-CoDel",
    )

    # 5. Заключение
    add_heading(doc, "Заключение", level=2)
    doc.add_text(
        "Применение алгоритма CoDel снижает сетевую задержку более чем в 18 раз по сравнению с классическим "
        "механизмом DropTail без снижения эффективной пропускной способности линии. Алгоритм FQ-CoDel "
        "рекомендуется в качестве базовой дисциплины очередей на пограничных сетевых интерфейсах."
    )

    # 6. Список источников
    add_heading(doc, "Список использованных источников", level=2)
    add_bibliography(
        doc,
        [
            "Gettys J., Nichols K. Bufferbloat: Dark Buffers in the Internet // Communications of the ACM. 2012. Vol. 55, No. 1. P. 57–65.",
            "Nichols K., Jacobson V. Controlling Queue Delay // ACM Queue. 2012. Vol. 10, No. 5. P. 20–34.",
            "RFC 8290. The Flow Queue CoDel Packet Scheduler and Active Queue Management Algorithm / T. Hoeiland-Joergensen et al. 2018. 35 p.",
        ],
    )

    out_docx_path = Path(out_docx)
    out_docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx_path)

    if out_pdf:
        update_and_export_pdf(out_docx_path, out_pdf)

    return out_docx_path


if __name__ == "__main__":
    docx = build_short_report()
    print(f"Краткий отчет успешно создан: {docx}")
