"""Метаданные пресетов (``PresetInfo``), глобальное обнаружение (``~/.gostwriter/presets``) и управление файлами пресетов."""

from __future__ import annotations

import importlib.util
import os
import re
import shutil
import sys
import textwrap
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Literal

from ..basics import Basics
from ..doc_config import DocConfig
from ..errors import ConfigError, join_path
from . import _common as common

ENV_USER_PRESETS_DIR = "GOSTWRITER_PRESETS_DIR"
_VALID_PRESET_NAME = re.compile(r"^[a-z0-9][a-z0-9_]*$")
_PRESET_KEYS = frozenset(
    {
        "name",
        "title",
        "description",
        "when_to_use",
        "aliases",
        "base",
        "options",
        "instructions",
        "inherit_instructions",
        "templates",
    }
)

PresetSource = Literal["builtin", "user", "runtime"]
PresetBuilder = Callable[..., DocConfig]


@dataclass
class PresetInfo:
    """Метаданные пресета для программного выбора, CLI и AI-скиллов."""

    name: str
    title: str
    description: str
    when_to_use: str = ""
    aliases: tuple[str, ...] = ()
    base: str | None = None
    options: dict[str, str] = field(default_factory=dict)
    instructions: tuple[str, ...] = ()
    inherit_instructions: bool = False
    templates: dict[str, str] = field(default_factory=dict)
    source: PresetSource = "user"
    path: Path | None = None
    error: str | None = None

    def to_dict(self) -> dict[str, Any]:
        """Преобразовать метаданные в JSON-совместимый словарь."""
        return {
            "name": self.name,
            "title": self.title,
            "description": self.description,
            "when_to_use": self.when_to_use,
            "aliases": list(self.aliases),
            "base": self.base,
            "options": dict(self.options),
            "instructions": list(self.instructions),
            "inherit_instructions": self.inherit_instructions,
            "templates": dict(self.templates),
            "source": self.source,
            "path": str(self.path) if self.path is not None else None,
            "error": self.error,
        }


@dataclass
class LoadedPreset:
    """Внутренняя запись обнаруженного пресета (метаданные + билдер, если загрузка успешна)."""

    info: PresetInfo
    builder: PresetBuilder | None = None


def norm_preset_name(name: str) -> str:
    """Нормализовать имя или алиас пресета (``strip().lower().replace('-', '_')``)."""
    return str(name).strip().lower().replace("-", "_")


def validate_canonical_name(name: str, path: str = "name") -> str:
    """Проверить и нормализовать каноническое имя пресета (безопасный ASCII-идентификатор)."""
    key = norm_preset_name(name)
    if not key:
        raise ConfigError("имя пресета не может быть пустым", path)
    if not _VALID_PRESET_NAME.fullmatch(key):
        raise ConfigError(
            f"недопустимое имя пресета {name!r}: разрешены только латиница, цифры и '_' (начинается с буквы или цифры)",
            path,
        )
    return key


def user_presets_dir() -> Path:
    """Каталог глобальных пользовательских пресетов (``GOSTWRITER_PRESETS_DIR`` или ``~/.gostwriter/presets``)."""
    override = os.environ.get(ENV_USER_PRESETS_DIR, "").strip()
    if override:
        return Path(override).expanduser()
    return Path.home() / ".gostwriter" / "presets"


def _require_nonempty_str(value: Any, path: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ConfigError("ожидалась непустая строка", path)
    return value.strip()


def _parse_aliases(raw: Any, canonical_name: str, path: str) -> tuple[str, ...]:
    if raw is None:
        return ()
    if isinstance(raw, (str, bytes)) or not isinstance(raw, Sequence):
        raise ConfigError("ожидался список строк-алиасов", path)
    out: list[str] = []
    seen: set[str] = {canonical_name}
    for idx, item in enumerate(raw):
        if not isinstance(item, str) or not item.strip():
            raise ConfigError("алиас должен быть непустой строкой", join_path(path, idx))
        alias = norm_preset_name(item)
        if alias and alias not in seen:
            seen.add(alias)
            out.append(alias)
    return tuple(out)


def _parse_options_meta(raw: Any, path: str) -> dict[str, str]:
    if raw is None:
        return {}
    if not isinstance(raw, Mapping):
        raise ConfigError("ожидался словарь {имя_опции: описание}", path)
    out: dict[str, str] = {}
    for key, val in raw.items():
        if not isinstance(key, str) or not key.strip():
            raise ConfigError("имя опции должно быть непустой строкой", path)
        if not isinstance(val, str):
            raise ConfigError("описание опции должно быть строкой", join_path(path, key))
        out[key.strip()] = val.strip()
    return out


def _parse_instructions(raw: Any, path: str) -> tuple[str, ...]:
    if raw is None:
        return ()
    if isinstance(raw, str):
        text = textwrap.dedent(raw).strip()
        return (text,) if text else ()
    if isinstance(raw, bytes) or not isinstance(raw, Sequence):
        raise ConfigError("ожидалась строка или список строк с инструкциями для агента", path)
    out: list[str] = []
    for idx, item in enumerate(raw):
        if not isinstance(item, str):
            raise ConfigError("инструкция должна быть строкой", join_path(path, idx))
        text = textwrap.dedent(item).strip()
        if text:
            out.append(text)
    return tuple(out)


def _parse_templates(raw: Any, path: str) -> dict[str, str]:
    if raw is None:
        return {}
    if not isinstance(raw, Mapping):
        raise ConfigError("ожидался словарь {имя_шаблона: текст_или_код_шаблона}", path)
    out: dict[str, str] = {}
    for key, val in raw.items():
        if not isinstance(key, str) or not key.strip():
            raise ConfigError("ключ шаблона должен быть непустой строкой", path)
        if not isinstance(val, str) or not val.strip():
            raise ConfigError("содержимое шаблона должно быть непустой строкой", join_path(path, key))
        out[key.strip()] = textwrap.dedent(val).strip("\r\n")
    return out


def _parse_bool(raw: Any, path: str) -> bool:
    if not isinstance(raw, bool):
        raise ConfigError("ожидалось булево значение (True/False)", path)
    return raw


def parse_preset_info(
    raw: PresetInfo | Mapping[str, Any],
    *,
    source: PresetSource,
    path: Path | None = None,
    prefix: str = "PRESET",
) -> PresetInfo:
    """Проверить и нормализовать шапку ``PRESET`` (dict или ``PresetInfo``)."""
    if isinstance(raw, PresetInfo):
        name = validate_canonical_name(raw.name, join_path(prefix, "name"))
        title = _require_nonempty_str(raw.title, join_path(prefix, "title"))
        description = _require_nonempty_str(raw.description, join_path(prefix, "description"))
        if not isinstance(raw.when_to_use, str):
            raise ConfigError("ожидалась строка", join_path(prefix, "when_to_use"))
        aliases = _parse_aliases(raw.aliases, name, join_path(prefix, "aliases"))
        base = norm_preset_name(raw.base) if isinstance(raw.base, str) and raw.base.strip() else None
        options = _parse_options_meta(raw.options, join_path(prefix, "options"))
        instructions = _parse_instructions(raw.instructions, join_path(prefix, "instructions"))
        inherit_instructions = _parse_bool(raw.inherit_instructions, join_path(prefix, "inherit_instructions"))
        templates = _parse_templates(raw.templates, join_path(prefix, "templates"))
        return PresetInfo(
            name=name,
            title=title,
            description=description,
            when_to_use=raw.when_to_use.strip(),
            aliases=aliases,
            base=base,
            options=options,
            instructions=instructions,
            inherit_instructions=inherit_instructions,
            templates=templates,
            source=source,
            path=path if path is not None else raw.path,
            error=raw.error,
        )

    if not isinstance(raw, Mapping):
        raise ConfigError("шапка PRESET должна быть словарём или PresetInfo", prefix)

    for key in raw:
        if key not in _PRESET_KEYS:
            raise ConfigError(
                f"неизвестное поле шапки (допустимые: {sorted(_PRESET_KEYS)})",
                join_path(prefix, str(key)),
            )

    if "name" not in raw:
        raise ConfigError("отсутствует обязательное поле 'name'", join_path(prefix, "name"))
    name = validate_canonical_name(str(raw["name"]) if raw["name"] is not None else "", join_path(prefix, "name"))
    title = _require_nonempty_str(raw.get("title"), join_path(prefix, "title"))
    description = _require_nonempty_str(raw.get("description"), join_path(prefix, "description"))

    raw_when = raw.get("when_to_use", "")
    if raw_when is None:
        raw_when = ""
    if not isinstance(raw_when, str):
        raise ConfigError("ожидалась строка", join_path(prefix, "when_to_use"))

    raw_base = raw.get("base")
    if raw_base is not None and not isinstance(raw_base, str):
        raise ConfigError("ожидалась строка или None", join_path(prefix, "base"))
    base = norm_preset_name(raw_base) if isinstance(raw_base, str) and raw_base.strip() else None

    raw_inherit = raw.get("inherit_instructions", False)
    inherit_instructions = _parse_bool(raw_inherit, join_path(prefix, "inherit_instructions"))

    return PresetInfo(
        name=name,
        title=title,
        description=description,
        when_to_use=raw_when.strip(),
        aliases=_parse_aliases(raw.get("aliases"), name, join_path(prefix, "aliases")),
        base=base,
        options=_parse_options_meta(raw.get("options"), join_path(prefix, "options")),
        instructions=_parse_instructions(raw.get("instructions"), join_path(prefix, "instructions")),
        inherit_instructions=inherit_instructions,
        templates=_parse_templates(raw.get("templates"), join_path(prefix, "templates")),
        source=source,
        path=path,
    )


def _import_preset_module(file_path: Path) -> Any:
    """Импортировать Python-модуль пресета по пути в изолированное пространство имён."""
    resolved = file_path.resolve()
    stem = norm_preset_name(resolved.stem) or "preset"
    mod_name = f"gostwriter._user_presets.{stem}_{abs(hash(str(resolved)))}"
    sys.modules.pop(mod_name, None)
    spec = importlib.util.spec_from_file_location(mod_name, str(resolved))
    if spec is None or spec.loader is None:
        raise ConfigError(f"не удалось загрузить модуль пресета: {file_path}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[mod_name] = mod
    try:
        spec.loader.exec_module(mod)
    except Exception:
        sys.modules.pop(mod_name, None)
        raise
    return mod


def load_preset_module(file_path: Path, *, source: PresetSource = "user") -> LoadedPreset:
    """Строго загрузить модуль пресета: проверить ``PRESET`` и найти вызываемый ``build``."""
    mod = _import_preset_module(file_path)
    raw_meta = getattr(mod, "PRESET", None)
    if raw_meta is None:
        raise ConfigError("в файле пресета отсутствует словарь/объект шапки PRESET", "PRESET")
    info = parse_preset_info(raw_meta, source=source, path=file_path)

    builder = getattr(mod, "build", None)
    if builder is None:
        builder = getattr(mod, info.name, None)
    if not callable(builder):
        raise ConfigError("в файле пресета отсутствует вызываемая функция build(basics=None, **options)", "build")
    return LoadedPreset(info=info, builder=builder)


def _broken_entry(file_path: Path, exc: Exception) -> LoadedPreset:
    name = norm_preset_name(file_path.stem) or file_path.stem
    return LoadedPreset(
        info=PresetInfo(
            name=name,
            title=file_path.stem,
            description="(ошибка загрузки пресета)",
            source="user",
            path=file_path,
            error=str(exc),
        ),
        builder=None,
    )


def _build_info_index(
    user_entries: list[LoadedPreset],
    builtin_info: Mapping[str, PresetInfo] | None,
) -> dict[str, PresetInfo]:
    by_key: dict[str, PresetInfo] = {}
    for canon, binfo in (builtin_info or {}).items():
        by_key[canon] = binfo
        for alias in binfo.aliases:
            by_key[alias] = binfo
    for entry in user_entries:
        if entry.info.error is not None:
            continue
        by_key[entry.info.name] = entry.info
        for alias in entry.info.aliases:
            by_key[alias] = entry.info
    return by_key


def resolve_inherited_instructions(
    info: PresetInfo,
    by_key: Mapping[str, PresetInfo],
    *,
    visiting: tuple[str, ...] = (),
) -> tuple[str, ...]:
    """Собрать инструкции пресета с учётом ``inherit_instructions`` и защитой от циклов."""
    if not info.inherit_instructions:
        return info.instructions
    if not info.base:
        raise ConfigError(
            "inherit_instructions=True требует указания базового пресета в поле 'base'",
            "PRESET.inherit_instructions",
        )
    if info.base in visiting:
        raise ConfigError(
            f"цикл наследования инструкций: {' -> '.join([*visiting, info.base])}",
            "PRESET.base",
        )
    parent = by_key.get(info.base)
    if parent is None:
        raise ConfigError(
            f"базовый пресет {info.base!r} не найден для inherit_instructions=True",
            "PRESET.base",
        )
    parent_rules = resolve_inherited_instructions(parent, by_key, visiting=(*visiting, info.name))
    return tuple(dict.fromkeys([*parent_rules, *info.instructions]))


def scan_user_presets(
    directory: Path,
    reserved_keys: set[str],
    builtin_info: Mapping[str, PresetInfo] | None = None,
) -> list[LoadedPreset]:
    """Прочитать все ``*.py`` в ``directory`` (кроме ``_*.py``), изолируя ошибки по каждому файлу."""
    if not directory.is_dir():
        return []

    files = sorted(
        (p for p in directory.iterdir() if p.is_file() and p.suffix.lower() == ".py" and not p.name.startswith("_")),
        key=lambda p: p.name.lower(),
    )
    entries: list[LoadedPreset] = []
    seen_user_keys: dict[str, Path] = {}

    for file_path in files:
        try:
            loaded = load_preset_module(file_path, source="user")
            keys = [loaded.info.name, *loaded.info.aliases]
            for key in keys:
                if key in reserved_keys:
                    raise ConfigError(
                        f"имя/алиас {key!r} конфликтует со встроенным пресетом и не может его перекрывать",
                        "PRESET",
                    )
                if key in seen_user_keys:
                    raise ConfigError(
                        f"имя/алиас {key!r} уже занят файлом {seen_user_keys[key].name}",
                        "PRESET",
                    )
            for key in keys:
                seen_user_keys[key] = file_path
            entries.append(loaded)
        except Exception as exc:
            entries.append(_broken_entry(file_path, exc))

    # Вторая фаза: разрешение inherit_instructions после загрузки всех файлов (не зависит от алфавитного порядка).
    if any(e.info.error is None and e.info.inherit_instructions for e in entries):
        by_key = _build_info_index(entries, builtin_info)
        resolved_entries: list[LoadedPreset] = []
        for entry in entries:
            if entry.info.error is not None or not entry.info.inherit_instructions:
                resolved_entries.append(entry)
                continue
            try:
                merged_rules = resolve_inherited_instructions(entry.info, by_key, visiting=(entry.info.name,))
                resolved_entries.append(
                    LoadedPreset(info=replace(entry.info, instructions=merged_rules), builder=entry.builder)
                )
            except Exception as exc:
                assert entry.info.path is not None
                resolved_entries.append(_broken_entry(entry.info.path, exc))
        return resolved_entries

    return entries


def dir_signature(directory: Path) -> tuple[tuple[str, int, int], ...]:
    """Лёгкая сигнатура каталога пользовательских пресетов для инвалидации кэша."""
    if not directory.is_dir():
        return ()
    sig: list[tuple[str, int, int]] = []
    for p in sorted(directory.iterdir(), key=lambda x: x.name.lower()):
        if p.is_file() and p.suffix.lower() == ".py" and not p.name.startswith("_"):
            st = p.stat()
            sig.append((str(p), st.st_mtime_ns, st.st_size))
    return tuple(sig)


def validate_preset_file(
    file_path: str | Path,
    *,
    builtin_keys: set[str],
    existing_user_entries: list[LoadedPreset],
    builtin_info: Mapping[str, PresetInfo] | None = None,
    allow_replace: bool = False,
) -> tuple[PresetInfo, list[str]]:
    """Проверить файл пользовательского пресета перед установкой: метаданные, конфликты и smoke-сборку."""
    src = Path(file_path)
    if not src.is_file():
        raise ConfigError(f"файл пресета не найден: {src}", "file")
    if src.suffix.lower() != ".py":
        raise ConfigError(f"пресет должен быть Python-файлом (.py), получено: {src.suffix or '<без расширения>'}", "file")

    try:
        loaded = load_preset_module(src, source="user")
    except ConfigError:
        raise
    except Exception as exc:
        raise ConfigError(f"ошибка при импорте {src}: {exc}", "file") from None

    info = loaded.info
    builder = loaded.builder
    assert builder is not None

    warnings: list[str] = []
    if not info.when_to_use:
        warnings.append("поле PRESET['when_to_use'] не заполнено — ИИ сложнее автоматически выбирать пресет")

    keys = [info.name, *info.aliases]
    for key in keys:
        if key in builtin_keys:
            raise ConfigError(
                f"имя/алиас {key!r} конфликтует со встроенным пресетом",
                "PRESET.name" if key == info.name else "PRESET.aliases",
            )

    for existing in existing_user_entries:
        if existing.info.error is not None:
            continue
        if existing.info.name == info.name:
            if existing.info.path is not None and src.resolve() == existing.info.path.resolve():
                continue
            if not allow_replace:
                raise ConfigError(
                    f"пользовательский пресет {info.name!r} уже установлен ({existing.info.path}); передайте --force для замены",
                    "PRESET.name",
                )
            continue
        other_keys = {existing.info.name, *existing.info.aliases}
        overlap = [k for k in keys if k in other_keys]
        if overlap:
            raise ConfigError(
                f"имя/алиас {overlap[0]!r} уже занят пользовательским пресетом {existing.info.name!r}",
                "PRESET.aliases",
            )

    if info.inherit_instructions:
        temp_entries = [e for e in existing_user_entries if e.info.name != info.name]
        temp_entries.append(LoadedPreset(info=info, builder=builder))
        by_key = _build_info_index(temp_entries, builtin_info)
        merged_rules = resolve_inherited_instructions(info, by_key, visiting=(info.name,))
        info = replace(info, instructions=merged_rules)

    # Smoke-тест: сборка по умолчанию
    try:
        cfg_default = builder(None)
    except Exception as exc:
        raise ConfigError(f"ошибка при вызове build(None): {exc}", "build") from None
    if not isinstance(cfg_default, DocConfig):
        raise ConfigError(
            f"build(None) должен возвращать DocConfig, получено {type(cfg_default).__name__}",
            "build",
        )
    cfg_default.name = info.name
    common.finalize(cfg_default)
    cfg_default.validate()

    # Smoke-тест: проброс Basics (нужен для with_basics() и TOML [basics])
    probe_basics = Basics(font_body="Arial", dash="en", nested_list_mode="staircase")
    try:
        cfg_probe = builder(probe_basics)
    except Exception as exc:
        raise ConfigError(
            f"ошибка при вызове build(Basics(...)): {exc} (проверьте сигнатуру def build(basics=None, **options))",
            "build",
        ) from None
    if not isinstance(cfg_probe, DocConfig):
        raise ConfigError(
            f"build(Basics(...)) должен возвращать DocConfig, получено {type(cfg_probe).__name__}",
            "build",
        )
    cfg_probe.name = info.name
    common.finalize(cfg_probe)
    cfg_probe.validate()
    if cfg_probe.basics != probe_basics:
        warnings.append(
            "build(basics) не сохранил переданный Basics (возможно, в базовый пресет не передан аргумент basics); "
            "with_basics() и [basics] в TOML могут работать некорректно"
        )

    return info, warnings


def install_preset_file(
    file_path: str | Path,
    *,
    builtin_keys: set[str],
    existing_user_entries: list[LoadedPreset],
    builtin_info: Mapping[str, PresetInfo] | None = None,
    force: bool = False,
) -> tuple[PresetInfo, list[str]]:
    """Проверить и установить файл пресета в ``user_presets_dir()``."""
    info, warnings = validate_preset_file(
        file_path,
        builtin_keys=builtin_keys,
        existing_user_entries=existing_user_entries,
        builtin_info=builtin_info,
        allow_replace=force,
    )
    dest_dir = user_presets_dir()
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / f"{info.name}.py"
    src = Path(file_path)
    if src.resolve() != target.resolve():
        shutil.copy2(src, target)
    return replace(info, source="user", path=target), warnings


def scaffold_preset_file(
    out_path: str | Path,
    *,
    name: str = "my_uni",
    base: str = "gost_732_2017",
    builtin_keys: set[str],
    force: bool = False,
) -> Path:
    """Создать заготовку Python-файла пресета с шапкой ``PRESET`` и функцией ``build``."""
    canon = validate_canonical_name(name, "name")
    if canon in builtin_keys:
        raise ConfigError(f"имя {canon!r} занято встроенным пресетом", "name")
    base_norm = norm_preset_name(base)
    if base_norm in {"vkr", "vkr_dik", "vkr_dik_2018", "dik"}:
        base_canon = "vkr"
        base_call = "presets.vkr_dik_2018(basics)"
    elif base_norm in {"gost_732_2017", "gost", "gost_732", "7.32_2017", "nir"}:
        base_canon = "gost_732_2017"
        base_call = "presets.gost_732_2017(basics)"
    else:
        base_canon = base_norm
        base_call = f"get_preset({base_canon!r}, basics)"

    target = Path(out_path)
    if target.exists() and not force:
        raise ConfigError(f"файл уже существует: {target} (передайте --force для перезаписи)", "output")

    extra_import = ", get_preset" if base_canon not in {"gost_732_2017", "vkr"} else ""
    content = f'''"""Пользовательский пресет GostWriter: {canon}."""

from __future__ import annotations

from gostwriter import Basics, DocConfig, presets{extra_import}

PRESET = {{
    "name": "{canon}",
    "title": "Мой пресет ({canon})",
    "description": "Краткое описание стандарта оформления и ключевых отличий от {base_canon}.",
    "when_to_use": "Когда пользователь запрашивает оформление по правилам {canon}.",
    "aliases": [],
    "base": "{base_canon}",
    "options": {{}},
    # Опционально — правила поведения для AI-агента и шаблоны блоков (например, титульник):
    # "inherit_instructions": False,
    # "instructions": [
    #     "Не добавляй приложения (<appendix>), если пользователь не попросил явно.",
    #     "Используй шаблон title_page, заполнив реквизиты из запроса пользователя.",
    # ],
    # "templates": {{
    #     "title_page": "...",
    # }},
}}


def build(basics: Basics | None = None) -> DocConfig:
    """Собрать DocConfig для пресета {canon!r}."""
    cfg = {base_call}
    # Примеры настройки параметров:
    # cfg.page.margins.left_mm = 25.0
    # cfg.styles.update("heading_1", run={{"size_pt": 15}}, para={{"align": "center"}})
    # cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"
    return cfg
'''
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(content, encoding="utf-8", newline="\n")
    return target
