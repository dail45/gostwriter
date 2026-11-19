"""Главный скрипт генерации руководства и шаблона стилей ВКР в формате .docx."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from gostwriter import DashStyle, GostDocument, StandardPreset, create_document, update_and_export_pdf

from ..paths import (
    DEFAULT_TOML_CONFIG,
    DEFAULT_VKR_DOCX,
    DEFAULT_VKR_PDF,
    ensure_generated_charts,
)
from .appendices import build_appendices
from .front_and_sections_1_4 import build_front_matter, build_sections_1_to_4
from .section_5_formatting import build_section_5
from .sections_6_8_and_back import build_sections_6_to_8_and_end


def build_vkr_document(
    out_path: str | Path = DEFAULT_VKR_DOCX,
    *,
    doc_code: str | None = None,
    dash: DashStyle | str | None = None,
    toml_path: str | Path | None = DEFAULT_TOML_CONFIG,
) -> GostDocument:
    """Собрать и сохранить полный .docx документ руководства и шаблона ВКР."""
    ensure_generated_charts()

    overrides = {}
    if doc_code is not None:
        overrides["doc_code"] = doc_code
    if dash is not None:
        overrides["dash"] = dash

    cfg_file = Path(toml_path) if toml_path and Path(toml_path).is_file() else None
    doc = create_document(
        preset=StandardPreset.VKR_DIK_2018,
        toml_path=cfg_file,
        **overrides,
    )

    build_front_matter(doc)
    build_sections_1_to_4(doc)
    build_section_5(doc)
    build_sections_6_to_8_and_end(doc)
    build_appendices(doc)

    doc.save_docx(out_path)
    return doc


def parse_args(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(
        description="Сборка .docx руководства и шаблона стилей ВКР по учебному пособию Д.И. Дика."
    )
    parser.add_argument(
        "output",
        nargs="?",
        default=None,
        help="Путь к итоговому .docx файлу (по умолчанию docs/output/Руководство_и_шаблон_ВКР.docx).",
    )
    parser.add_argument("-o", "--out", dest="output_opt", default=None, help="Путь к выходному .docx файлу.")
    parser.add_argument("--doc-code", default=None, help="Обозначение документа для верхнего колонтитула.")
    parser.add_argument("--dash", choices=["em", "en"], default=None, help="Вариант тире (em или en).")
    parser.add_argument("--regen-charts", action="store_true", help="Перегенерировать диаграммы ГОСТ перед сборкой.")
    parser.add_argument("--update-toc", action="store_true", help="Обновить оглавление и поля через MS Word.")
    parser.add_argument(
        "--pdf",
        nargs="?",
        const=str(DEFAULT_VKR_PDF),
        default=None,
        help="Экспортировать документ в PDF через MS Word (подразумевает --update-toc).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    raw_out = args.output_opt or args.output
    out_path = Path(raw_out).resolve() if raw_out else DEFAULT_VKR_DOCX

    if args.regen_charts:
        ensure_generated_charts(force=True)

    try:
        gdoc = build_vkr_document(out_path, doc_code=args.doc_code, dash=args.dash)
    except PermissionError:
        print(
            f"Ошибка доступа: файл '{out_path}' сейчас открыт в Microsoft Word.\n"
            "Закройте документ в Word и повторите запуск, либо укажите другой путь.",
            file=sys.stderr,
        )
        sys.exit(1)

    raw = gdoc.raw_doc
    print(f"Successfully generated: {out_path}")
    print(f"Total paragraphs: {len(raw.paragraphs)}, tables: {len(raw.tables)}, styles: {len(raw.styles)}")

    if args.update_toc or args.pdf:
        res = update_and_export_pdf(out_path, pdf_path=args.pdf)
        print("Word update:", res)


if __name__ == "__main__":
    main()
