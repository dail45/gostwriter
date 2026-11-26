"""Пример неразрушающего открытия, редактирования в произвольных местах и перевода документа в ГОСТ 7.32-2017."""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

import docx
from docx.shared import Pt, RGBColor

from gostwriter import (
    ParagraphStyle,
    StandardPreset,
    append_table_row,
    open_document,
    set_table_cell,
)


def _create_messy_draft(path: Path) -> None:
    """Создать типичный нестилизованный черновик со split-плейсхолдерами и таблицей."""
    raw = docx.Document()
    h1 = raw.add_heading("Введение", level=1)
    if h1.runs:
        h1.runs[0].font.color.rgb = RGBColor(0x00, 0x33, 0x99)

    p = raw.add_paragraph()
    r1 = p.add_run("Отчет подготовил {{AUT")
    r1.bold = True
    r2 = p.add_run("HOR}} для компании {{ORG}}.")
    r2.font.name = "Arial"
    r2.font.size = Pt(11)

    raw.add_heading("1 Результаты тестирования", level=1)
    raw.add_paragraph("Ниже показана таблица исходных метрик.")
    raw.add_paragraph("{{INSERT_LIST_HERE}}")
    raw.add_paragraph("Вывод по первому этапу.")

    tbl = raw.add_table(rows=2, cols=2, style="Table Grid")
    tbl.cell(0, 0).text = "Компонент"
    tbl.cell(0, 1).text = "Статус"
    tbl.cell(1, 0).text = "Ядро"
    tbl.cell(1, 1).text = "Ожидание"

    raw.add_heading("Заключение", level=1)
    raw.add_paragraph("Предварительные выводы сформулированы.")
    raw.save(str(path))


def edit_and_standardize(out_path: str | Path) -> Path:
    with tempfile.TemporaryDirectory() as tmp:
        draft_path = Path(tmp) / "messy_draft.docx"
        _create_messy_draft(draft_path)

        # Открываем документ и сразу переводим в стандарт по умолчанию (ГОСТ 7.32-2017)
        doc = open_document(
            draft_path,
            config=StandardPreset.GOST_732_2017,
            apply_preset=True,
            restyle_tables=True,
        )

        # 1. Заполняем плейсхолдеры (даже разорванные по разным runs)
        doc.fill_placeholders({"AUTHOR": "Сидоров А.В.", "ORG": "ООО «ТехноСервис»"})

        # 2. Заменяем маркер-плейсхолдер позиционной вставкой списка
        with doc.insert_before("{{INSERT_LIST_HERE}}", replace_anchor=True):
            doc.add_digit_list(
                ["Проверена совместимость с Word", "Подтверждено сохранение таблиц и сносок"],
                auto_punctuate=True,
            )

        # 3. Редактируем существующую таблицу
        tbl = doc.find_table(header_contains="Компонент")
        set_table_cell(tbl, 1, 1, "Готово")
        append_table_row(tbl, ["Экспортер DOTX", "Протестировано"])

        # 4. Вставляем итоговый абзац строго в конец раздела "1 Результаты тестирования"
        with doc.insert_at_section_end("Результаты тестирования"):
            doc.add_note("Раздел дополнен автоматически без потери исходного содержимого.")

        # 5. Вставляем дополнительный абзац в самый конец Заключения
        doc.insert_text_after("Предварительные выводы сформулированы.", "Документ готов к передаче на нормоконтроль.")

        return doc.save(out_path)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("edited_gost_report.docx")
    saved = edit_and_standardize(target)
    print(f"Edited & converted to GOST 7.32-2017: {saved}")
