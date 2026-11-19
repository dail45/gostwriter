"""Скрипт генерации научно-технического отчёта по ГОСТ 7.32-2017 с использованием библиотеки GostWriter."""

from __future__ import annotations

import tempfile
from pathlib import Path

import matplotlib.pyplot as plt
from gostwriter import (
    ApprovalBlock,
    CharacterStyle,
    NirAbstractData,
    NirTitlePageData,
    Span,
    StandardPreset,
    SupervisorEntry,
    add_bibliography,
    add_code_block,
    add_dash_list,
    add_figure,
    add_formula,
    add_heading,
    add_letter_list,
    add_nir_abstract,
    add_nir_title_page,
    add_note,
    add_point,
    add_table,
    add_text,
    create_document,
    omml_frac,
    omml_run,
    omml_sub,
    update_and_export_pdf,
)


def _generate_latency_chart(png_path: Path) -> None:
    """Генерация графика зависимости задержки передачи от сетевой нагрузки."""
    plt.figure(figsize=(6.2, 3.0), dpi=200)
    plt.rcParams["font.family"] = "DejaVu Sans"

    load = [10, 25, 40, 55, 70, 85, 95]
    delay_fifo = [2.1, 4.8, 12.5, 34.0, 92.0, 210.0, 480.0]
    delay_codel = [2.0, 3.2, 5.1, 8.4, 14.2, 22.0, 31.5]

    plt.plot(load, delay_fifo, marker="s", markersize=4, color="#c00000", linewidth=1.6, label="FIFO (DropTail)")
    plt.plot(load, delay_codel, marker="o", markersize=4, color="#1f4e79", linewidth=1.8, label="CoDel (AQM)")

    plt.xlabel("Сетевая нагрузка, %", fontsize=10)
    plt.ylabel("Задержка передачи (RTT), мс", fontsize=10)
    plt.grid(True, linestyle="--", alpha=0.5)
    plt.legend(frameon=True, facecolor="white", edgecolor="none", fontsize=9)
    plt.tight_layout()
    plt.savefig(png_path)
    plt.close()


def generate_report(output_path: Path) -> Path:
    """Сборка научно-технического отчёта по ГОСТ 7.32-2017."""
    doc = create_document(StandardPreset.GOST_732_2017)

    # 1. ТИТУЛЬНЫЙ ЛИСТ НИР (ГОСТ 7.32-2017, раздел 4 и Приложение А)
    add_nir_title_page(
        doc,
        NirTitlePageData(
            ministry=("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ", "РОССИЙСКОЙ ФЕДЕРАЦИИ"),
            org_full_name="Федеральное государственное автономное образовательное учреждение высшего образования «Национальный исследовательский университет «Московский институт электронной техники»",
            org_short_name="(НИУ МИЭТ)",
            udk="004.724",
            nioktr_reg="126021000015-4",
            ikrbs_reg="226021000032-1",
            approved_by=ApprovalBlock(
                label="УТВЕРЖДАЮ",
                position_lines=("Проректор по научной работе НИУ МИЭТ", "д-р техн. наук, профессор"),
                signer_name="С. А. Гаврилов",
            ),
            nir_title="ИССЛЕДОВАНИЕ МЕТОДОВ АДАПТИВНОГО УПРАВЛЕНИЯ СЕТЕВЫМИ ОЧЕРЕДЯМИ В ВЫСОКОНАГРУЖЕННЫХ КАНАЛАХ СВЯЗИ",
            report_title="Разработка и экспериментальная оценка алгоритма динамической разгрузки буферов",
            report_kind="промежуточный",
            supervisors=[
                SupervisorEntry(
                    role_and_title="Руководитель НИР,\nканд. техн. наук, доцент",
                    name="А. В. Смирнов",
                    signature_caption="подпись, дата",
                ),
            ],
            place="Москва, Зеленоград",
            year=2026,
        ),
    )

    # 2. РЕФЕРАТ (ГОСТ 7.32-2017, п. 5.3)
    add_nir_abstract(
        doc,
        NirAbstractData(
            pages=3,
            books=1,
            figures=1,
            tables=1,
            sources=4,
            appendices=0,
            keywords=[
                "АКТИВНОЕ УПРАВЛЕНИЕ ОЧЕРЕДЯМИ",
                "AQM",
                "CODEL",
                "BUFFERBLOAT",
                "ЗАДЕРЖКА ПАКЕТОВ",
                "ПРОПУСКНАЯ СПОСОБНОСТЬ",
                "КАЧЕСТВО ОБСЛУЖИВАНИЯ",
            ],
            paragraphs=[
                "Отчет содержит результаты теоретического и экспериментального исследования современных механизмов активного управления сетевыми очередями (Active Queue Management, AQM).",
                "Объектом исследования являются сетевые интерфейсы высокоскоростных маршрутизаторов пакетов в условиях импульсных всплесков трафика. Цель работы — анализ явления избыточной буферизации (Bufferbloat) и математическое обоснование применения контролируемой задержки CoDel для минимизации джиттера и задержки передачи при сохранении предельной пропускной способности канала.",
            ],
        ),
    )

    # 3. СОДЕРЖАНИЕ
    doc.add_toc()

    # 4. ВВЕДЕНИЕ
    doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)
    doc.add_text(
        "В современных мультисервисных сетях связи ключевым фактором деградации интерактивного трафика "
        "(видеоконференцсвязи, потокового аудио и систем реального времени) выступает проблема избыточной "
        "буферизации сетевых пакетов, известная в литературе как эффект Bufferbloat [1]. Традиционный подход, "
        "основанный на дисциплине обслуживания FIFO (First In, First Out) с политикой сброса пакетов по переполнению "
        "(DropTail), приводит к росту задержки кругового обращения (RTT) до сотен миллисекунд."
    )
    p_intro = doc.add_text(
        "Целью настоящей научно-исследовательской работы является проведение сравнительного анализа современных "
        "алгоритмов активного управления очередями AQM и оценка их влияния на задержку и пропускную способность "
        "вычислительных узлов."
    )
    doc.add_footnote(
        p_intro,
        "Исследование выполнено в рамках государственного задания Министерства науки и высшего образования РФ.",
    )

    # 5. РАЗДЕЛ 1
    doc.add_heading("1 Теоретические основы и математическая модель задержки", level=1)
    doc.add_text(
        "Для оценки эффективности механизмов предотвращения переполнения буфера рассматривается "
        "модель очереди M/M/1 с входящим пуассоновским потоком интенсивностью λ и экспоненциальным "
        "временем обслуживания с интенсивностью μ. Согласно теории телетрафика, устойчивое состояние "
        "достигается при коэффициенте загрузки канала ρ < 1 [2]."
    )

    # Формула со сноской и экспликацией
    # W_ож = lambda / (mu * (mu - lambda))
    formula_xml = (
        omml_sub(omml_run("W"), omml_run("ож", style_italic=False))
        + omml_run(" = ")
        + omml_frac(
            omml_run("λ"),
            omml_run("μ") + omml_run(" · ") + omml_run("(") + omml_run("μ") + omml_run(" − ") + omml_run("λ") + omml_run(")"),
        )
    )
    doc.add_formula(
        formula_xml,
        number_str="1",
        explication=[
            ("Wож", "среднее время ожидания пакета в буфере очереди, с"),
            ("λ", "интенсивность поступления пакетов в сетевой интерфейс, 1/с"),
            ("μ", "интенсивность обработки пакетов сетевым адаптером, 1/с"),
        ],
    )

    doc.add_text("Критерии выбора оптимального механизма управления сетевыми буферами включают:")
    doc.add_dash_list(
        [
            "независимость параметров алгоритма от пропускной способности линии связи",
            "минимизацию времени нахождения пакетов в очереди при отсутствии потерь пропускной способности",
            "простоту аппаратной реализации в микросхемах сетевых коммутаторов",
        ],
        auto_punctuate=True,
    )

    doc.add_text("В соответствии с классификацией механизмов AQM выделяются следующие этапы обработки:")
    doc.add_letter_list(
        [
            "фиксация времени пребывания пакета в буфере при извлечении из очереди (sojourn time)",
            "сравнение минимального наблюдаемого времени за интервал с целевым порогом target (обычно 5 мс)",
            "переход в режим превентивного сброса при устойчивом превышении интервала наблюдения",
        ],
        auto_punctuate=True,
    )

    # 6. РАЗДЕЛ 2
    doc.add_heading("2 Экспериментальное исследование и сравнительные характеристики", level=1)
    doc.add_point("2.1 Результаты тестирования алгоритмов под синтетической нагрузкой представлены в таблице 1.")

    # Сумма ширин = 35 + 40 + 45 + 45 = 165.0 мм (точно под ГОСТ 7.32-2017)
    doc.add_table(
        [["Алгоритм", "Класс управления", "Средняя задержка, мс", "Коэффициент джиттера, %"]],
        [
            ["FIFO (DropTail)", "Пассивный (хвостовой сброс)", "342,4", "28,6"],
            ["RED (Random Early)", "Вероятностный сброс", "87,1", "14,2"],
            ["CoDel (Controlled)", "Активный (по времени задержки)", "18,5", "4,1"],
            ["FQ-CoDel", "Гибридный (попотоковый CoDel)", "9,3", "1,8"],
        ],
        [35.0, 40.0, 45.0, 45.0],
        caption_num="1",
        caption_title="Сравнительные показатели алгоритмов буферизации",
    )

    doc.add_point("2.2 Анализ динамики задержки кругового обращения (RTT) при росте нагрузки приведен на рисунке 1.")

    with tempfile.TemporaryDirectory() as tmp_dir:
        chart_file = Path(tmp_dir) / "latency.png"
        _generate_latency_chart(chart_file)
        doc.add_figure(
            chart_file,
            "Зависимость задержки передачи от сетевой нагрузки для дисциплин FIFO и CoDel",
            number="1",
            width_mm=135.0,
        )

    doc.add_note(
        "В алгоритме CoDel сброс пакета происходит только в том случае, если минимальная задержка пребывания "
        "пакетов в очереди за интервал 100 мс устойчиво превышает пороговое значение 5 мс."
    )

    doc.add_text(
        [
            "Пример конфигурирования дисциплины ",
            Span("fq_codel", style=CharacterStyle.INLINE_CODE),
            " на интерфейсе Linux приведен в листинге 1.",
        ]
    )

    doc.add_code_block(
        [
            "# Настройка попотоковой дисциплины FQ-CoDel через утилиту iproute2 (tc)",
            "sudo tc qdisc replace dev eth0 root fq_codel target 5ms interval 100ms",
            "tc -s qdisc show dev eth0",
        ],
        caption="Листинг 1 — Команды активации дисциплины FQ-CoDel",
    )

    # 7. ЗАКЛЮЧЕНИЕ
    doc.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False, in_toc=True)
    doc.add_text(
        "В результате проведённого исследования продемонстрировано, что применение активного управления "
        "очередями CoDel и FQ-CoDel позволяет снизить задержку передачи пакетов в 18–35 раз по сравнению "
        "со стандартным механизмом DropTail при сохранении 99,4 % полезной пропускной способности линии. "
        "Результаты работы рекомендуются к внедрению в архитектуру пограничных маршрутизаторов корпоративных сетей."
    )

    # 8. СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ
    doc.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1, numbered=False, in_toc=True)
    add_bibliography(
        doc,
        [
            "Gettys J., Nichols K. Bufferbloat: Dark Buffers in the Internet // Communications of the ACM. 2012. Vol. 55, No. 1. P. 57–65.",
            "Клейнрок Л. Теория массового обслуживания : пер. с англ. / под ред. В. И. Неймана. М. : Машиностроение, 1979. 432 с.",
            "Nichols K., Jacobson V. Controlling Queue Delay // ACM Queue. 2012. Vol. 10, No. 5. P. 20–34.",
            "RFC 8290. The Flow Queue CoDel Packet Scheduler and Active Queue Management Algorithm / T. Hoeiland-Joergensen et al. 2018. 35 p.",
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    return output_path


if __name__ == "__main__":
    out_file = Path("docs/output/Исследование_сетевых_очередей_ГОСТ_7.32-2017.docx")
    generate_report(out_file)
    print(f"Документ успешно создан: {out_file.resolve()}")
