"""Генератор чистого .dotx шаблона строго по ГОСТ 7.32-2017 (Отчет о НИР)."""

from __future__ import annotations

import argparse
from pathlib import Path

from gostwriter import StandardPreset, build_dotx_template, verify_dotx_with_word

from ..paths import DEFAULT_GOST732_DOTX, DEFAULT_TOML_CONFIG


def generate_gost732_dotx(
    out_path: str | Path = DEFAULT_GOST732_DOTX,
    *,
    dash: str | None = None,
    amendment_right_10mm: bool = False,
    toml_path: str | Path | None = DEFAULT_TOML_CONFIG,
) -> Path:
    """Создать пустой .dotx шаблон ГОСТ 7.32-2017 (поля 20/20/30/15, нижний колонтитул, 37 стилей)."""
    overrides = {}
    if dash is not None:
        overrides["dash"] = dash
    if amendment_right_10mm:
        overrides["margin_right_mm"] = 10.0
    cfg_file = Path(toml_path) if toml_path and Path(toml_path).is_file() else None
    return build_dotx_template(
        out_path,
        preset=StandardPreset.GOST_732_2017,
        toml_path=cfg_file,
        **overrides,
    )


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Генерация чистого шаблона Шаблон_ГОСТ_7.32-2017.dotx.")
    parser.add_argument("-o", "--out", default=str(DEFAULT_GOST732_DOTX), help="Путь к .dotx файлу.")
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
    )
    print(f"Generated GOST 7.32-2017 template: {out}")
    if args.verify_word:
        print("Word verification:", verify_dotx_with_word(out))


if __name__ == "__main__":
    main()
