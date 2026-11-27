"""Реестр пресетов: встроенные (``gost_732_2017``, ``vkr``), runtime (``register_preset``) и глобальные (``~/.gostwriter/presets``).

Билдер — функция ``fn(basics: Basics | None = None, **opts) -> DocConfig``. ``get_preset`` после вызова проставляет
``cfg.name`` (каноническое имя), ``cfg.options`` (переданные ``opts``) и вызывает ``finalize(cfg)``.
"""

from __future__ import annotations

import contextvars
from collections.abc import Mapping
from dataclasses import replace
from pathlib import Path
from typing import Any

from ...enums import StandardPreset
from ..basics import Basics
from ..doc_config import DocConfig
from ..errors import ConfigError
from . import _common as common
from ._discovery import (
    ENV_USER_PRESETS_DIR,
    LoadedPreset,
    PresetBuilder,
    PresetInfo,
    dir_signature,
    install_preset_file as _install_preset_file,
    norm_preset_name as _norm,
    parse_preset_info,
    scan_user_presets,
    scaffold_preset_file as _scaffold_preset_file,
    user_presets_dir,
    validate_preset_file as _validate_preset_file,
)
from .gost_732_2017 import PRESET as _GOST_META, gost_732_2017
from .vkr_dik_2018 import PRESET as _VKR_META, vkr_dik_2018

_BUILTIN_BUILDERS: dict[str, PresetBuilder] = {
    StandardPreset.GOST_732_2017.value: gost_732_2017,
    StandardPreset.VKR_DIK_2018.value: vkr_dik_2018,
}

_BUILTIN_INFO: dict[str, PresetInfo] = {
    StandardPreset.GOST_732_2017.value: parse_preset_info(
        _GOST_META, source="builtin", path=Path(__file__).with_name("gost_732_2017.py")
    ),
    StandardPreset.VKR_DIK_2018.value: parse_preset_info(
        _VKR_META, source="builtin", path=Path(__file__).with_name("vkr_dik_2018.py")
    ),
}

_BUILTIN_ALIASES: dict[str, str] = {}
for _canon, _binfo in _BUILTIN_INFO.items():
    for _al in _binfo.aliases:
        _BUILTIN_ALIASES[_al] = _canon

_BUILTIN_RESERVED_KEYS: set[str] = set(_BUILTIN_INFO) | set(_BUILTIN_ALIASES)

# Исторически открытый словарь для встроенных + runtime-пресетов (tests/test_config_v2.py очищает через _REGISTRY.pop).
_REGISTRY: dict[str, PresetBuilder] = dict(_BUILTIN_BUILDERS)
_RUNTIME_INFO: dict[str, PresetInfo] = {}

_USER_CACHE: tuple[Path, tuple[tuple[str, int, int], ...], list[LoadedPreset]] | None = None
_ACTIVE_BUILD_STACK: contextvars.ContextVar[tuple[str, ...]] = contextvars.ContextVar(
    "_ACTIVE_PRESET_BUILD_STACK", default=()
)


def refresh_presets() -> None:
    """Сбросить кэш сканирования пользовательской папки пресетов."""
    global _USER_CACHE
    _USER_CACHE = None


def _get_user_entries() -> list[LoadedPreset]:
    global _USER_CACHE
    directory = user_presets_dir()
    sig = dir_signature(directory)
    if _USER_CACHE is not None and _USER_CACHE[0] == directory and _USER_CACHE[1] == sig:
        return _USER_CACHE[2]
    entries = scan_user_presets(directory, _BUILTIN_RESERVED_KEYS, _BUILTIN_INFO)
    _USER_CACHE = (directory, sig, entries)
    return entries


def _sync_runtime_info() -> None:
    stale = [k for k in _RUNTIME_INFO if k not in _REGISTRY]
    for k in stale:
        del _RUNTIME_INFO[k]


def _runtime_preset_info(key: str) -> PresetInfo:
    if key in _RUNTIME_INFO:
        return _RUNTIME_INFO[key]
    return PresetInfo(
        name=key,
        title=key,
        description="Пользовательский пресет, зарегистрированный в коде через register_preset().",
        source="runtime",
    )


def register_preset(
    name: str,
    fn: PresetBuilder,
    *,
    info: PresetInfo | Mapping[str, Any] | None = None,
    replace: bool = False,
) -> None:
    """Зарегистрировать билдер пресета в текущем процессе под именем ``name``."""
    _sync_runtime_info()
    key = _norm(name)
    if not key:
        raise ConfigError("имя пресета не может быть пустым", "name")
    if key in _REGISTRY and not replace:
        raise ConfigError(f"пресет {key!r} уже зарегистрирован", "name")
    if not replace:
        for entry in _get_user_entries():
            if entry.info.error is None and (entry.info.name == key or key in entry.info.aliases):
                raise ConfigError(f"пресет {key!r} уже зарегистрирован в {entry.info.path}", "name")
    _REGISTRY[key] = fn
    if info is not None:
        meta = dict(info) if isinstance(info, Mapping) else info
        if isinstance(meta, dict) and "name" not in meta:
            meta["name"] = key
        parsed = parse_preset_info(meta, source="runtime")
        if parsed.inherit_instructions:
            if not parsed.base:
                raise ConfigError("inherit_instructions=True требует указания base", "PRESET.inherit_instructions")
            if parsed.base == key:
                raise ConfigError(f"цикл наследования инструкций: {key} -> {key}", "PRESET.base")
            base_rules = get_preset_info(parsed.base).instructions
            parsed = replace(parsed, instructions=tuple(dict.fromkeys([*base_rules, *parsed.instructions])))
        _RUNTIME_INFO[key] = parsed
    elif key not in _BUILTIN_INFO:
        _RUNTIME_INFO[key] = PresetInfo(
            name=key,
            title=key,
            description="Пользовательский пресет, зарегистрированный в коде через register_preset().",
            source="runtime",
        )


def available_presets() -> list[str]:
    """Имена всех доступных (валидных) пресетов: встроенных, runtime и глобальных пользовательских."""
    return [p.name for p in list_presets(include_broken=False)]


def list_presets(*, include_broken: bool = False) -> list[PresetInfo]:
    """Список метаданных всех пресетов (встроенных, runtime и глобальных пользовательских)."""
    _sync_runtime_info()
    out: list[PresetInfo] = []
    seen: set[str] = set()

    for key in _REGISTRY:
        if key in _BUILTIN_INFO and key not in _RUNTIME_INFO:
            out.append(_BUILTIN_INFO[key])
        else:
            out.append(_runtime_preset_info(key))
        seen.add(key)

    for entry in _get_user_entries():
        if entry.info.error is not None:
            if include_broken:
                out.append(entry.info)
            continue
        if entry.info.name not in seen:
            out.append(entry.info)
            seen.add(entry.info.name)

    return out


def _resolve_entry(name: "str | StandardPreset") -> tuple[PresetInfo, PresetBuilder | None]:
    _sync_runtime_info()
    key = _norm(name)
    if not key:
        raise ConfigError(f"неизвестный пресет {name!r}; доступные: {available_presets()}", "preset")

    # 1. Runtime override / built-in registry
    if key in _REGISTRY:
        if key in _BUILTIN_INFO and key not in _RUNTIME_INFO:
            return _BUILTIN_INFO[key], _REGISTRY[key]
        return _runtime_preset_info(key), _REGISTRY[key]

    # 2. User presets (canonical name or alias)
    for entry in _get_user_entries():
        if entry.info.name == key or key in entry.info.aliases:
            return entry.info, entry.builder

    # 3. Runtime aliases
    for rkey, rinfo in _RUNTIME_INFO.items():
        if key in rinfo.aliases and rkey in _REGISTRY:
            return rinfo, _REGISTRY[rkey]

    # 4. Built-in aliases (and StandardPreset aliases)
    canon = _BUILTIN_ALIASES.get(key)
    if canon is None:
        try:
            canon = StandardPreset.parse(name).value
        except ValueError:
            canon = None
    if canon is not None and canon in _REGISTRY:
        info = _RUNTIME_INFO.get(canon, _BUILTIN_INFO[canon])
        return info, _REGISTRY[canon]

    raise ConfigError(f"неизвестный пресет {name!r}; доступные: {available_presets()}", "preset")


def get_preset_info(name: "str | StandardPreset", *, include_broken: bool = False) -> PresetInfo:
    """Получить метаданные пресета по имени или алиасу."""
    info, _builder = _resolve_entry(name)
    if info.error is not None and not include_broken:
        raise ConfigError(f"не удалось загрузить пресет {name!r} ({info.path}): {info.error}", "preset")
    return info


def get_preset(name: "str | StandardPreset", basics: Basics | None = None, **opts: Any) -> DocConfig:
    """Собрать пресет по имени или алиасу (встроенному, runtime или глобальному пользовательскому)."""
    info, builder = _resolve_entry(name)
    if info.error is not None or builder is None:
        raise ConfigError(f"не удалось загрузить пресет {name!r} ({info.path}): {info.error}", "preset")
    stack = _ACTIVE_BUILD_STACK.get()
    if info.name in stack:
        cycle = " -> ".join([*stack, info.name])
        raise ConfigError(f"обнаружен цикл вызова пресетов: {cycle}", "preset")
    token = _ACTIVE_BUILD_STACK.set((*stack, info.name))
    try:
        cfg = builder(basics, **opts)
    finally:
        _ACTIVE_BUILD_STACK.reset(token)
    if not isinstance(cfg, DocConfig):
        raise ConfigError(f"билдер пресета {info.name!r} должен возвращать DocConfig, получено {type(cfg).__name__}", "preset")
    cfg.name = info.name
    cfg.options = dict(opts)
    common.finalize(cfg)
    return cfg


def validate_preset_file(file_path: str | Path, *, allow_replace: bool = False) -> tuple[PresetInfo, list[str]]:
    """Проверить пользовательский ``.py``-файл пресета (шапка, конфликты, сборка с дефолтными и изменёнными Basics)."""
    return _validate_preset_file(
        file_path,
        builtin_keys=_BUILTIN_RESERVED_KEYS,
        existing_user_entries=_get_user_entries(),
        builtin_info=_BUILTIN_INFO,
        allow_replace=allow_replace,
    )


def install_preset_file(file_path: str | Path, *, force: bool = False) -> tuple[PresetInfo, list[str]]:
    """Проверить и установить пользовательский пресет в глобальную папку ``user_presets_dir()``."""
    info, warnings = _install_preset_file(
        file_path,
        builtin_keys=_BUILTIN_RESERVED_KEYS,
        existing_user_entries=_get_user_entries(),
        builtin_info=_BUILTIN_INFO,
        force=force,
    )
    refresh_presets()
    return get_preset_info(info.name), warnings


def remove_preset_file(name: str) -> PresetInfo:
    """Удалить глобальный пользовательский пресет по имени (или имени файла для битого пресета)."""
    key = _norm(name)
    if not key:
        raise ConfigError("имя пресета не может быть пустым", "preset")
    if key in _BUILTIN_RESERVED_KEYS:
        raise ConfigError(f"нельзя удалить встроенный пресет {key!r}", "preset")
    for entry in _get_user_entries():
        if entry.info.name == key or key in entry.info.aliases:
            if entry.info.path is not None and entry.info.path.exists():
                entry.info.path.unlink()
            refresh_presets()
            return entry.info
    raise ConfigError(f"пользовательский пресет {name!r} не найден в {user_presets_dir()}", "preset")


def scaffold_preset_file(
    out_path: str | Path,
    *,
    name: str = "my_uni",
    base: str = "gost_732_2017",
    force: bool = False,
) -> Path:
    """Создать шаблон ``.py``-файла пользовательского пресета."""
    return _scaffold_preset_file(
        out_path,
        name=name,
        base=base,
        builtin_keys=_BUILTIN_RESERVED_KEYS,
        force=force,
    )


__all__ = [
    "ENV_USER_PRESETS_DIR",
    "PresetInfo",
    "available_presets",
    "get_preset",
    "get_preset_info",
    "gost_732_2017",
    "install_preset_file",
    "list_presets",
    "refresh_presets",
    "register_preset",
    "remove_preset_file",
    "scaffold_preset_file",
    "user_presets_dir",
    "validate_preset_file",
    "vkr_dik_2018",
]
