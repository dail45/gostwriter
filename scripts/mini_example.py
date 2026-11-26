"""Мини-пример: одностраничный документ по ГОСТ 7.32-2017.

Заголовок, текст, перечисление, таблица с двухуровневой шапкой, рисунок
и свой стиль абзаца (12 пт, одинарный интервал).

Запуск:
    python scripts/mini_example.py [out.docx]
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

from gostwriter import create_document, presets


def _make_chart(png_path: Path) -> None:
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots(figsize=(5.0, 2.2), dpi=200)
    ax.bar(["Пн", "Вт", "Ср", "Чт", "Пт"], [12, 18, 15, 22, 19], color="#4a6fa5")
    ax.set_ylabel("Заявок, шт.")
    ax.grid(axis="y", linestyle="--", alpha=0.5)
    fig.tight_layout()
    fig.savefig(png_path)
    plt.close(fig)


def build(out_path: str | Path) -> Path:
    cfg = presets.gost_732_2017()

    # Свой стиль: копия «Обычного», но 12 пт, одинарный интервал, без абзацного отступа.
    # (Весь документ в 12 пт: presets.gost_732_2017(Basics(size_body_pt=12)).)
    cfg.styles.derive(
        "normal", "small_text",
        name="Текст мелкий", style_id="GostSmallText", base="normal",
        run={"size_pt": 12},
        para={"line_spacing": 1.0, "first_line_cm": 0.0, "space_before_pt": 2.0},
    )

    doc = create_document(cfg)

    # Номер раздела («1») подставляет автонумерация стиля, в тексте его не пишем
    doc.add_heading("Результаты пилотного запуска", level=1)
    doc.add_text(
        "В течение рабочей недели служба поддержки обрабатывала заявки по новой схеме. "
        "Основные изменения процесса:"
    )
    doc.add_dash_list([
        "заявки распределяются автоматически по загрузке операторов",
        "срочные обращения выделяются в отдельную очередь",
        "ответ клиенту фиксируется в карточке заявки",
    ])

    doc.add_text("Сводные показатели приведены в таблице 1.")
    # Двухуровневая шапка: строки headers + объединения (строка1, столбец1, строка2, столбец2)
    doc.add_table(
        [
            ["Показатель", "Неделя 1", "", "Неделя 2", ""],
            ["", "до", "после", "до", "после"],
        ],
        [
            ["Среднее время ответа, мин", "42", "19", "40", "17"],
            ["Доля заявок, закрытых за сутки, %", "71", "88", "73", "93"],
        ],
        [65.0, 25.0, 25.0, 25.0, 25.0],  # сумма ≤ ширины полосы набора (165 мм)
        header_merges=[
            (0, 0, 1, 0),  # «Показатель» — на две строки шапки
            (0, 1, 0, 2),  # «Неделя 1» — над «до» и «после»
            (0, 3, 0, 4),  # «Неделя 2»
        ],
        col_aligns=["left", "center", "center", "center", "center"],
        caption_num="1",
        caption_title="Показатели обработки заявок",
        add_trailing_spacer=False,
    )
    doc.add_text("Источник: журнал заявок службы поддержки.", style="small_text")

    doc.add_text("Распределение заявок по дням недели показано на рисунке 1.")
    with tempfile.TemporaryDirectory() as tmp:
        chart = Path(tmp) / "chart.png"
        _make_chart(chart)
        doc.add_figure(chart, "Количество заявок по дням недели", number="1", width_mm=120.0)

    return doc.save(out_path)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("mini_example.docx")
    print(f"Сохранено: {build(target)}")
