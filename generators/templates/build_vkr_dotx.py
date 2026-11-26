"""Генератор чистого .dotx шаблона для оформления ВКР (по пособию Д.И. Дика)."""

from __future__ import annotations

import argparse
from pathlib import Path

from gostwriter import build_dotx_template, verify_dotx_with_word
from gostwriter.config import Basics, presets

from .._config import CONFIG_HELP, apply_overrides, config_from_file
from ..paths import DEFAULT_VKR_DOTX


def generate_vkr_dotx(
    out_path: str | Path = DEFAULT_VKR_DOTX,
    *,
    doc_code: str | None = None,
    dash: str | None = None,
    config: str | Path | None = None,
) -> Path:
    """Создать пустой .dotx шаблон ВКР (поля 25/15/25/10, верхний колонтитул с кодом, 37 стилей).

    ``config`` — путь к TOML v2: используется вместо встроенного пресета, ``dash`` / ``doc_code`` накладываются
    поверх него.
    """
    if config is not None:
        cfg = apply_overrides(config_from_file(config), dash=dash, doc_code=doc_code)
    else:
        cfg = presets.vkr_dik_2018(Basics() if dash is None else Basics(dash=dash))
        if doc_code is not None and cfg.header_footer.doc_code is not None:
            cfg.header_footer.doc_code.text = doc_code
    return build_dotx_template(out_path, config=cfg)


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Генерация чистого шаблона Шаблон_ВКР.dotx.")
    parser.add_argument("-o", "--out", default=str(DEFAULT_VKR_DOTX), help="Путь к .dotx файлу.")
    parser.add_argument("--config", default=None, metavar="PATH", help=CONFIG_HELP)
    parser.add_argument("--doc-code", default=None, help="Обозначение документа в верхнем колонтитуле.")
    parser.add_argument("--dash", choices=["em", "en"], default=None, help="Вариант тире (em или en).")
    parser.add_argument("--verify-word", action="store_true", help="Проверить шаблон через MS Word COM.")
    args = parser.parse_args(argv)

    out = generate_vkr_dotx(args.out, doc_code=args.doc_code, dash=args.dash, config=args.config)
    print(f"Generated VKR template: {out}")
    if args.verify_word:
        print("Word verification:", verify_dotx_with_word(out))


if __name__ == "__main__":
    main()
