"""Мини-пример на разметке GWML: эквивалент scripts/mini_example.py.

Запуск:
    python scripts/mini_example_gwml.py [out.docx]
"""

from __future__ import annotations

import sys
from pathlib import Path

from gostwriter import create_document, presets


def _make_fig():
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots(figsize=(5.0, 2.2), dpi=200)
    ax.bar(["Пн", "Вт", "Ср", "Чт", "Пт"], [12, 18, 15, 22, 19], color="#4a6fa5")
    ax.set_ylabel("Заявок, шт.")
    ax.grid(axis="y", linestyle="--", alpha=0.5)
    fig.tight_layout()
    return fig


def build(out_path: str | Path) -> Path:
    cfg = presets.gost_732_2017()
    cfg.styles.derive(
        "normal",
        "small_text",
        name="Текст мелкий",
        style_id="GostSmallText",
        base="normal",
        run={"size_pt": 12},
        para={"line_spacing": 1.0, "first_line_cm": 0.0, "space_before_pt": 2.0},
    )

    fig = _make_fig()
    try:
        doc = create_document(cfg)
        doc.write(
            """
            # Результаты пилотного запуска

            В течение рабочей недели служба поддержки обрабатывала заявки по новой схеме.
            Основные изменения процесса:

            - заявки распределяются автоматически по загрузке операторов
            - срочные обращения выделяются в отдельную очередь
            - ответ клиенту фиксируется в карточке заявки

            Сводные показатели приведены в таблице <ref tab:kpi/>.

            <table id=tab:kpi title="Показатели обработки заявок" widths="65 25 25 25 25" align="l c c c c" spacer=no>
            Показатель                         | Неделя 1 | <     | Неделя 2 | <
            ^                                  | до       | после | до       | после
            ===
            Среднее время ответа, мин          | 42       | 19    | 40       | 17
            Доля заявок, закрытых за сутки, %  | 71       | 88    | 73       | 93
            </table>
            <p style=small_text>Источник: журнал заявок службы поддержки.</p>

            Распределение заявок по дням недели показано на рисунке <ref fig:days/>.

            <figure id=fig:days src=@chart width=120>Количество заявок по дням недели</figure>
            """,
            chart=fig,
        )
        return doc.save(out_path)
    finally:
        import matplotlib.pyplot as plt

        plt.close(fig)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("mini_example_gwml.docx")
    print(f"Сохранено: {build(target)}")
