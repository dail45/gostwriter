"""Реестр пресетов: ``get_preset("gost_732_2017")``, ``register_preset("my_uni", fn)``, ``available_presets()``.

Билдер — функция ``fn(basics: Basics | None = None, **opts) -> DocConfig``. ``get_preset`` после вызова проставляет
``cfg.name`` (имя регистрации) и ``cfg.options`` (переданные ``opts``): по ним ``DocConfig.with_basics`` повторно
находит билдер. Билдер, вызванный напрямую (не через ``get_preset``), обязан сам выставить ``name``/``options``.
"""

from __future__ import annotations

from typing import Any, Callable

from ...enums import StandardPreset
from ..basics import Basics
from ..doc_config import DocConfig
from ..errors import ConfigError
from .gost_732_2017 import gost_732_2017
from .vkr_dik_2018 import vkr_dik_2018

PresetBuilder = Callable[..., DocConfig]

_REGISTRY: dict[str, PresetBuilder] = {
    StandardPreset.GOST_732_2017.value: gost_732_2017,
    StandardPreset.VKR_DIK_2018.value: vkr_dik_2018,
}


def _norm(name: str) -> str:
    return str(name).strip().lower().replace("-", "_")


def register_preset(name: str, fn: PresetBuilder, *, replace: bool = False) -> None:
    """Зарегистрировать билдер пресета под именем ``name`` (повторная регистрация — только с ``replace=True``)."""
    key = _norm(name)
    if not key:
        raise ConfigError("имя пресета не может быть пустым", "name")
    if key in _REGISTRY and not replace:
        raise ConfigError(f"пресет {key!r} уже зарегистрирован", "name")
    _REGISTRY[key] = fn


def available_presets() -> list[str]:
    """Имена зарегистрированных пресетов."""
    return list(_REGISTRY)


def get_preset(name: "str | StandardPreset", basics: Basics | None = None, **opts: Any) -> DocConfig:
    """Собрать пресет по имени (или ``StandardPreset``); алиасы стандартных пресетов ("gost", "dik" ...) поддерживаются."""
    key = _norm(name)
    if key not in _REGISTRY:
        try:
            key = StandardPreset.parse(name).value
        except ValueError:
            raise ConfigError(
                f"неизвестный пресет {name!r}; доступные: {available_presets()}", "preset"
            ) from None
    cfg = _REGISTRY[key](basics, **opts)
    cfg.name = key
    cfg.options = dict(opts)
    return cfg


__all__ = ["available_presets", "get_preset", "gost_732_2017", "register_preset", "vkr_dik_2018"]
