"""CLI разметки GWML: ``gostwriter build`` и ``gostwriter check`` (impl §7)."""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

from ..config import ConfigError
from ..exporters.word_com import update_and_export_pdf
from .api import check, render
from .errors import MarkupError


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="gostwriter",
        description="Сборка и проверка документов Word из разметки GWML (.gw).",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    build = sub.add_parser("build", help="собрать .docx из файла .gw")
    build.add_argument("src", help="путь к входному файлу .gw")
    build.add_argument("-o", "--output", metavar="OUT.docx", help="путь выходного .docx (по умолчанию рядом с .gw)")
    build.add_argument("--pdf", action="store_true", help="обновить поля и экспортировать PDF через MS Word (Windows)")

    chk = sub.add_parser("check", help="проверить синтаксис, нумерацию, ссылки и ширины без сохранения")
    chk.add_argument("src", help="путь к файлу .gw")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    try:
        if args.command == "build":
            src = Path(args.src)
            out = Path(args.output) if args.output else src.with_suffix(".docx")
            saved = render(src, out)
            if args.pdf:
                pdf_out = saved.with_suffix(".pdf")
                update_and_export_pdf(saved, pdf_out)
                print(f"Сохранено: {saved} и {pdf_out}")
            else:
                print(f"Сохранено: {saved}")
        else:
            cfg, nodes, _state = check(args.src)
            print(f"OK: {args.src} (пресет {cfg.name}, узлов: {len(nodes)})")
    except MarkupError as exc:
        print(str(exc), file=sys.stderr)
        return 1
    except (ConfigError, OSError, subprocess.SubprocessError) as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
