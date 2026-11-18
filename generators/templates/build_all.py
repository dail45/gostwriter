"""Сборка обоих .dotx шаблонов (ВКР и ГОСТ 7.32-2017) одной командой."""

from __future__ import annotations

import argparse
from pathlib import Path

from word_style import verify_dotx_with_word

from ..paths import DEFAULT_GOST732_DOTX, DEFAULT_VKR_DOTX
from .build_gost732_dotx import generate_gost732_dotx
from .build_vkr_dotx import generate_vkr_dotx


def generate_all_templates(
    *,
    vkr_out: str | Path = DEFAULT_VKR_DOTX,
    gost_out: str | Path = DEFAULT_GOST732_DOTX,
    dash: str | None = None,
    doc_code: str | None = None,
    amendment_right_10mm: bool = False,
) -> tuple[Path, Path]:
    """Сгенерировать оба чистых .dotx шаблона и вернуть пути к ним."""
    p_vkr = generate_vkr_dotx(vkr_out, doc_code=doc_code, dash=dash)
    p_gost = generate_gost732_dotx(
        gost_out,
        dash=dash,
        amendment_right_10mm=amendment_right_10mm,
    )
    return p_vkr, p_gost


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Генерация обоих шаблонов .dotx (ВКР и ГОСТ 7.32-2017).")
    parser.add_argument("--dash", choices=["em", "en"], default=None, help="Вариант тире (em или en).")
    parser.add_argument("--doc-code", default=None, help="Код документа для шаблона ВКР.")
    parser.add_argument("--amendment-10mm", action="store_true", help="Правое поле 10 мм для ГОСТ 7.32-2017.")
    parser.add_argument("--verify-word", action="store_true", help="Проверить оба .dotx через MS Word COM.")
    args = parser.parse_args(argv)

    p_vkr, p_gost = generate_all_templates(
        dash=args.dash,
        doc_code=args.doc_code,
        amendment_right_10mm=args.amendment_10mm,
    )
    print(f"Generated: {p_vkr}")
    print(f"Generated: {p_gost}")

    if args.verify_word:
        print("Verify VKR .dotx:", verify_dotx_with_word(p_vkr))
        print("Verify GOST 7.32-2017 .dotx:", verify_dotx_with_word(p_gost))


if __name__ == "__main__":
    main()
