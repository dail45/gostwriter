"""Общие хелперы генераторов: загрузка пользовательского конфига TOML v2 и наложение CLI-флагов."""

from __future__ import annotations

from pathlib import Path

from gostwriter import ConfigError, DocConfig, load_config

CONFIG_HELP = (
    "Путь к конфигу TOML v2 (см. config.toml в корне репозитория). Если указан, используется вместо "
    "встроенного пресета; флаги --dash / --doc-code / --amendment-10mm накладываются поверх него. "
    "Без --config файл config.toml не читается."
)


def apply_overrides(
    cfg: DocConfig,
    *,
    dash: object | None = None,
    doc_code: str | None = None,
    amendment_right_10mm: bool = False,
) -> DocConfig:
    """Наложить поверх готового конфига значения CLI-флагов (правки пользователя в ``cfg`` сохраняются)."""
    if dash is not None:
        cfg = cfg.with_basics(dash=dash)
    if amendment_right_10mm:
        cfg.page.margins.right_mm = 10.0
        cfg.options["amendment_right_10mm"] = True
    if doc_code is not None and cfg.header_footer.doc_code is not None:
        cfg.header_footer.doc_code.text = doc_code
    return cfg


def config_from_file(path: str | Path) -> DocConfig:
    """Загрузить конфиг TOML v2 для генератора; ошибка файла или данных — ``SystemExit`` с читаемым сообщением."""
    try:
        return load_config(Path(path))
    except ConfigError as exc:
        raise SystemExit(f"Ошибка конфигурации (--config {path}): {exc}") from None
