"""Главный скрипт генерации руководства и шаблона стилей ВКР в формате .docx."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from gostwriter import DashStyle, GostDocument, create_document, update_and_export_pdf
from gostwriter.config import Basics, presets

from .._config import CONFIG_HELP, apply_overrides, config_from_file
from ..paths import (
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
    config: str | Path | None = None,
) -> GostDocument:
    """Собрать и сохранить полный .docx документ руководства и шаблона ВКР.

    ``config`` — путь к TOML v2: используется вместо встроенного пресета, ``dash`` / ``doc_code`` накладываются
    поверх него.
    """
    ensure_generated_charts()

    if config is not None:
        cfg = apply_overrides(config_from_file(config), dash=dash, doc_code=doc_code)
    else:
        cfg = presets.vkr_dik_2018(Basics() if dash is None else Basics(dash=dash))
        if doc_code is not None and cfg.header_footer.doc_code is not None:
            cfg.header_footer.doc_code.text = doc_code
    doc = create_document(cfg)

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
    parser.add_argument("--config", default=None, metavar="PATH", help=CONFIG_HELP)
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
        gdoc = build_vkr_document(out_path, doc_code=args.doc_code, dash=args.dash, config=args.config)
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
