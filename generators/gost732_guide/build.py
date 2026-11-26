"""Сборка эталонного документа-руководства по ГОСТ 7.32-2017 в формате .docx."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from gostwriter import DashStyle, GostDocument, create_document, update_and_export_pdf
from gostwriter.config import Basics, presets

from .._config import CONFIG_HELP, apply_overrides, config_from_file
from ..paths import (
    DEFAULT_GOST732_DOCX,
    DEFAULT_GOST732_PDF,
    ensure_generated_charts,
)
from .back_and_appendices import build_gost732_back_and_appendices
from .front_matter import build_gost732_front_matter
from .sections_main import build_gost732_main_sections


def build_gost732_document(
    out_path: str | Path = DEFAULT_GOST732_DOCX,
    *,
    dash: DashStyle | str | None = None,
    amendment_right_10mm: bool = False,
    config: str | Path | None = None,
) -> GostDocument:
    """Собрать и сохранить полный .docx документ «Руководство и шаблон ГОСТ 7.32-2017».

    ``config`` — путь к TOML v2: используется вместо встроенного пресета, ``dash`` / ``amendment_right_10mm``
    накладываются поверх него.
    """
    ensure_generated_charts()

    if config is not None:
        cfg = apply_overrides(config_from_file(config), dash=dash, amendment_right_10mm=amendment_right_10mm)
    else:
        basics = Basics() if dash is None else Basics(dash=dash)
        cfg = presets.gost_732_2017(basics, amendment_right_10mm=amendment_right_10mm)
    doc = create_document(cfg)

    build_gost732_front_matter(doc)
    build_gost732_main_sections(doc)
    build_gost732_back_and_appendices(doc)

    doc.save_docx(out_path)
    return doc


def parse_args(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(
        description="Сборка эталонного руководства и шаблона ГОСТ 7.32-2017 (.docx)."
    )
    parser.add_argument(
        "output",
        nargs="?",
        default=None,
        help="Путь к итоговому .docx файлу (по умолчанию docs/output/Руководство_и_шаблон_ГОСТ_7.32-2017.docx).",
    )
    parser.add_argument("-o", "--out", dest="output_opt", default=None, help="Путь к выходному .docx файлу.")
    parser.add_argument("--config", default=None, metavar="PATH", help=CONFIG_HELP)
    parser.add_argument("--dash", choices=["em", "en"], default=None, help="Вариант тире (em или en).")
    parser.add_argument(
        "--amendment-10mm",
        action="store_true",
        help="Использовать правое поле 10 мм по Поправке ИУС № 12-2018 (вместо 15 мм).",
    )
    parser.add_argument("--update-toc", action="store_true", help="Обновить оглавление и поля через MS Word.")
    parser.add_argument(
        "--pdf",
        nargs="?",
        const=str(DEFAULT_GOST732_PDF),
        default=None,
        help="Экспортировать документ в PDF через MS Word (подразумевает --update-toc).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    raw_out = args.output_opt or args.output
    out_path = Path(raw_out).resolve() if raw_out else DEFAULT_GOST732_DOCX

    try:
        gdoc = build_gost732_document(
            out_path,
            dash=args.dash,
            amendment_right_10mm=args.amendment_10mm,
            config=args.config,
        )
    except PermissionError:
        print(
            f"Ошибка доступа: файл '{out_path}' сейчас открыт в Microsoft Word.",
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
