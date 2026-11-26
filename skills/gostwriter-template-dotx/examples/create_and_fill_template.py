"""Пример генерации чистого шаблона .dotx по ГОСТ 7.32-2017 и сборки отчёта поверх него."""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

from gostwriter import DashStyle, StandardPreset, build_dotx_template, open_document
from gostwriter.config import Basics, presets


def build_and_use_template(out_dotx: str | Path, out_docx: str | Path) -> tuple[Path, Path]:
    tpl_path = build_dotx_template(
        out_dotx,
        config=presets.gost_732_2017(Basics(dash=DashStyle.EM_DASH)),
    )

    doc = open_document(tpl_path, config=StandardPreset.GOST_732_2017)
    doc.add_toc()
    doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False)
    doc.add_text("Документ сформирован на основе чистого шаблона .dotx по ГОСТ 7.32-2017.")
    doc.add_heading("1 Основные положения", level=1)
    doc.add_digit_list(["Использованы стили шаблона", "Нумерация страниц размещена по центру внизу"], auto_punctuate=True)
    docx_path = doc.save(out_docx)
    return tpl_path, docx_path


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        dotx_p, docx_p = build_and_use_template(sys.argv[1], sys.argv[2])
    else:
        tmp_dir = Path(tempfile.gettempdir())
        dotx_p, docx_p = build_and_use_template(tmp_dir / "gost_template.dotx", tmp_dir / "gost_from_template.docx")
    print(f"Template DOTX: {dotx_p}\nFilled DOCX: {docx_p}")
