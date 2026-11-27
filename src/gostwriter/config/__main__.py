"""CLI конфигурации: ``python -m gostwriter.config`` / ``gostwriter-config``.

    gostwriter-config dump <пресет | файл.toml> [--diff] [-o out.toml]
    gostwriter-config validate <файл.toml>
    gostwriter-config presets [--json] [--all]
    gostwriter-config preset init <out.py> [--name NAME] [--base gost_732_2017|vkr] [--force]
    gostwriter-config preset validate <файл.py> [--force]
    gostwriter-config preset add <файл.py> [--force]
    gostwriter-config preset show <имя> [--json]
    gostwriter-config preset remove <имя>
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .doc_config import DocConfig
from .errors import ConfigError
from .presets import (
    PresetInfo,
    available_presets,
    get_preset,
    get_preset_info,
    install_preset_file,
    list_presets,
    remove_preset_file,
    scaffold_preset_file,
    user_presets_dir,
    validate_preset_file,
)
from .toml_io import dump_toml, load_config


def _write_stream(stream, text: str) -> None:
    if hasattr(stream, "buffer"):
        stream.buffer.write(text.encode("utf-8"))
        stream.buffer.flush()
    else:  # pragma: no cover - текстовый поток в редких окружениях
        stream.write(text)
        stream.flush()


def _out(text: str) -> None:
    _write_stream(sys.stdout, text if text.endswith("\n") else text + "\n")


def _err(text: str) -> None:
    _write_stream(sys.stderr, text if text.endswith("\n") else text + "\n")


def _load(spec: str) -> DocConfig:
    """``file.toml`` / существующий файл -> load_config; иначе — имя пресета."""
    if spec.lower().endswith(".toml") or Path(spec).is_file():
        return load_config(Path(spec))
    return get_preset(spec)


def _format_preset_card(info: PresetInfo, *, show_templates: bool = False) -> str:
    tag = f"{info.source}, ОШИБКА" if info.error else info.source
    lines = [f"- {info.name} [{tag}] — {info.title}"]
    lines.append(f"  Описание: {info.description}")
    if info.when_to_use:
        lines.append(f"  Когда выбирать: {info.when_to_use}")
    if info.aliases:
        lines.append(f"  Алиасы: {', '.join(info.aliases)}")
    if info.base:
        base_note = f"{info.base} (наследует инструкции)" if info.inherit_instructions else info.base
        lines.append(f"  Базовый пресет: {base_note}")
    if info.options:
        opts = "; ".join(f"{k}: {v}" for k, v in info.options.items())
        lines.append(f"  Опции: {opts}")
    if info.instructions:
        lines.append("  Инструкции для агента:")
        for rule in info.instructions:
            lines.append(f"    * {rule}")
    if info.templates:
        lines.append(f"  Шаблоны: {', '.join(info.templates)}")
        if show_templates:
            for tname, tbody in info.templates.items():
                lines.append(f"  --- Шаблон [{tname}] ---")
                for tline in tbody.splitlines():
                    lines.append(f"    {tline}")
    if info.path is not None:
        lines.append(f"  Файл: {info.path}")
    if info.error:
        lines.append(f"  Ошибка: {info.error}")
    return "\n".join(lines)


def _print_warnings(warnings: list[str]) -> None:
    for w in warnings:
        _err(f"Предупреждение: {w}")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="gostwriter-config",
        description="Дамп, проверка конфигурации (TOML v2) и управление глобальными пресетами GostWriter.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    dump = sub.add_parser("dump", help="вывести итоговый конфиг в TOML v2")
    dump.add_argument("source", help=f"имя пресета ({', '.join(available_presets())}) или путь к файлу .toml")
    dump.add_argument("--diff", action="store_true", help="писать только отличия от пресета (extends)")
    dump.add_argument("-o", "--output", metavar="OUT.toml", help="записать в файл вместо stdout")

    val = sub.add_parser("validate", help="загрузить и проверить файл TOML v2")
    val.add_argument("file", help="путь к файлу .toml")

    ls = sub.add_parser("presets", help="показать все доступные пресеты (встроенные и пользовательские)")
    ls.add_argument("--json", action="store_true", help="вывести JSON для скриптов и AI-ассистентов")
    ls.add_argument("--all", action="store_true", help="включая сломанные файлы пользовательских пресетов")

    preset_cmd = sub.add_parser("preset", help="создать, проверить, установить, просмотреть или удалить пресет")
    psub = preset_cmd.add_subparsers(dest="preset_command", required=True)

    p_init = psub.add_parser("init", help="создать заготовку Python-файла пресета с шапкой PRESET")
    p_init.add_argument("output", help="путь выходного файла .py")
    p_init.add_argument("--name", default="my_uni", help="каноническое имя пресета (по умолчанию: my_uni)")
    p_init.add_argument("--base", default="gost_732_2017", help="базовый пресет (по умолчанию: gost_732_2017)")
    p_init.add_argument("--force", action="store_true", help="перезаписать существующий файл")

    p_val = psub.add_parser("validate", help="проверить Python-файл пресета без установки")
    p_val.add_argument("file", help="путь к файлу .py")
    p_val.add_argument("--force", action="store_true", help="игнорировать конфликт с уже установленным пресетом с тем же именем")

    p_add = psub.add_parser("add", help="проверить и установить пользовательский пресет глобально")
    p_add.add_argument("file", help="путь к файлу .py")
    p_add.add_argument("--force", action="store_true", help="перезаписать уже установленный пользовательский пресет")

    p_show = psub.add_parser("show", help="показать подробную информацию о пресете")
    p_show.add_argument("name", help="имя или алиас пресета")
    p_show.add_argument("--json", action="store_true", help="вывести JSON")

    p_rm = psub.add_parser("remove", help="удалить глобальный пользовательский пресет")
    p_rm.add_argument("name", help="имя (или алиас) пользовательского пресета")

    return parser


def _handle_presets(args: argparse.Namespace) -> int:
    items = list_presets(include_broken=args.all)
    pdir = user_presets_dir()
    if args.json:
        payload = {"presets_dir": str(pdir), "presets": [p.to_dict() for p in items]}
        _out(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    _out(f"Папка пользовательских пресетов: {pdir}")
    if not items:
        _out("Доступных пресетов нет.")
        return 0
    for info in items:
        _out(_format_preset_card(info))
    return 0


def _handle_preset_action(args: argparse.Namespace) -> int:
    action = args.preset_command
    if action == "init":
        out = scaffold_preset_file(args.output, name=args.name, base=args.base, force=args.force)
        _out(f"Создана заготовка пресета: {out}")
        return 0
    if action == "validate":
        info, warnings = validate_preset_file(args.file, allow_replace=args.force)
        _print_warnings(warnings)
        _out(f"OK: {info.name} ({info.title})")
        return 0
    if action == "add":
        info, warnings = install_preset_file(args.file, force=args.force)
        _print_warnings(warnings)
        _out(f"Установлен пресет {info.name!r} -> {info.path}")
        return 0
    if action == "show":
        info = get_preset_info(args.name, include_broken=True)
        if args.json:
            _out(json.dumps(info.to_dict(), ensure_ascii=False, indent=2))
        else:
            _out(_format_preset_card(info, show_templates=True))
        return 0
    if action == "remove":
        info = remove_preset_file(args.name)
        _out(f"Удалён пресет {info.name!r} ({info.path})")
        return 0
    raise AssertionError(f"неизвестная команда preset: {action}")  # pragma: no cover


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    try:
        if args.command == "dump":
            text = dump_toml(_load(args.source), args.output, diff_only=args.diff)
            if args.output:
                _err(f"Записано: {args.output}")
            else:
                _write_stream(sys.stdout, text)
        elif args.command == "validate":
            cfg = load_config(Path(args.file))
            _out(f"OK: {args.file} (extends = {cfg.name})")
        elif args.command == "presets":
            return _handle_presets(args)
        elif args.command == "preset":
            return _handle_preset_action(args)
    except (ConfigError, OSError) as exc:
        _err(f"Ошибка конфигурации: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
