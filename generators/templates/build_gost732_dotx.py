"""Генератор чистого .dotx шаблона строго по ГОСТ 7.32-2017 (Отчет о НИР)."""

from __future__ import annotations

import argparse
from pathlib import Path

from gostwriter import build_dotx_template, verify_dotx_with_word
from gostwriter.config import Basics, presets

from .._config import CONFIG_HELP, apply_overrides, config_from_file
from ..paths import DEFAULT_GOST732_DOTX


def generate_gost732_dotx(
    out_path: str | Path = DEFAULT_GOST732_DOTX,
    *,
    dash: str | None = None,
    amendment_right_10mm: bool = False,
    config: str | Path | None = None,
) -> Path:
    """Создать пустой .dotx шаблон ГОСТ 7.32-2017 (поля 20/20/30/15, нижний колонтитул, 37 стилей).

    ``config`` — путь к TOML v2: используется вместо встроенного пресета, ``dash`` / ``amendment_right_10mm``
    накладываются поверх него.
    """
    if config is not None:
        cfg = apply_overrides(config_from_file(config), dash=dash, amendment_right_10mm=amendment_right_10mm)
    else:
        basics = Basics() if dash is None else Basics(dash=dash)
        cfg = presets.gost_732_2017(basics, amendment_right_10mm=amendment_right_10mm)
    return build_dotx_template(out_path, config=cfg)


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Генерация чистого шаблона Шаблон_ГОСТ_7.32-2017.dotx.")
    parser.add_argument("-o", "--out", default=str(DEFAULT_GOST732_DOTX), help="Путь к .dotx файлу.")
    parser.add_argument("--config", default=None, metavar="PATH", help=CONFIG_HELP)
    parser.add_argument("--dash", choices=["em", "en"], default=None, help="Вариант тире (em или en).")
    parser.add_argument(
        "--amendment-10mm",
        action="store_true",
        help="Использовать правое поле 10 мм по Поправке ИУС № 12-2018.",
    )
    parser.add_argument("--verify-word", action="store_true", help="Проверить шаблон через MS Word COM.")
    args = parser.parse_args(argv)

    out = generate_gost732_dotx(
        args.out,
        dash=args.dash,
        amendment_right_10mm=args.amendment_10mm,
        config=args.config,
    )
    print(f"Generated GOST 7.32-2017 template: {out}")
    if args.verify_word:
        print("Word verification:", verify_dotx_with_word(out))


if __name__ == "__main__":
    main()
