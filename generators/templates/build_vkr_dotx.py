"""Генератор чистого .dotx шаблона для оформления ВКР (по пособию Д.И. Дика)."""

from __future__ import annotations

import argparse
from pathlib import Path

from gostwriter import StandardPreset, build_dotx_template, verify_dotx_with_word

from ..paths import DEFAULT_TOML_CONFIG, DEFAULT_VKR_DOTX


def generate_vkr_dotx(
    out_path: str | Path = DEFAULT_VKR_DOTX,
    *,
    doc_code: str | None = None,
    dash: str | None = None,
    toml_path: str | Path | None = DEFAULT_TOML_CONFIG,
) -> Path:
    """Создать пустой .dotx шаблон ВКР (поля 25/15/25/10, верхний колонтитул с кодом, 37 стилей)."""
    overrides = {}
    if doc_code is not None:
        overrides["doc_code"] = doc_code
    if dash is not None:
        overrides["dash"] = dash
    cfg_file = Path(toml_path) if toml_path and Path(toml_path).is_file() else None
    return build_dotx_template(
        out_path,
        preset=StandardPreset.VKR_DIK_2018,
        toml_path=cfg_file,
        **overrides,
    )


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Генерация чистого шаблона Шаблон_ВКР.dotx.")
    parser.add_argument("-o", "--out", default=str(DEFAULT_VKR_DOTX), help="Путь к .dotx файлу.")
    parser.add_argument("--doc-code", default=None, help="Обозначение документа в верхнем колонтитуле.")
    parser.add_argument("--dash", choices=["em", "en"], default=None, help="Вариант тире (em или en).")
    parser.add_argument("--verify-word", action="store_true", help="Проверить шаблон через MS Word COM.")
    args = parser.parse_args(argv)

    out = generate_vkr_dotx(args.out, doc_code=args.doc_code, dash=args.dash)
    print(f"Generated VKR template: {out}")
    if args.verify_word:
        print("Word verification:", verify_dotx_with_word(out))


if __name__ == "__main__":
    main()
