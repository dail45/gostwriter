"""CLI конфигурации: ``python -m gostwriter.config`` / ``gostwriter-config``.

    gostwriter-config dump <пресет | файл.toml> [--diff] [-o out.toml]
    gostwriter-config validate <файл.toml>
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .doc_config import DocConfig
from .errors import ConfigError
from .presets import available_presets, get_preset
from .toml_io import dump_toml, load_config


def _load(spec: str) -> DocConfig:
    """``file.toml`` / существующий файл -> load_config; иначе — имя пресета."""
    if spec.lower().endswith(".toml") or Path(spec).is_file():
        return load_config(Path(spec))
    return get_preset(spec)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="gostwriter-config",
        description="Дамп и проверка конфигурации GostWriter (TOML v2).",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    dump = sub.add_parser("dump", help="вывести итоговый конфиг в TOML v2")
    dump.add_argument("source", help=f"имя пресета ({', '.join(available_presets())}) или путь к файлу .toml")
    dump.add_argument("--diff", action="store_true", help="писать только отличия от пресета (extends)")
    dump.add_argument("-o", "--output", metavar="OUT.toml", help="записать в файл вместо stdout")

    val = sub.add_parser("validate", help="загрузить и проверить файл TOML v2")
    val.add_argument("file", help="путь к файлу .toml")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    try:
        if args.command == "dump":
            text = dump_toml(_load(args.source), args.output, diff_only=args.diff)
            if args.output:
                print(f"Записано: {args.output}", file=sys.stderr)
            else:
                sys.stdout.buffer.write(text.encode("utf-8"))
                sys.stdout.buffer.flush()
        else:
            cfg = load_config(Path(args.file))
            print(f"OK: {args.file} (extends = {cfg.name})")
    except (ConfigError, OSError) as exc:
        print(f"Ошибка конфигурации: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
