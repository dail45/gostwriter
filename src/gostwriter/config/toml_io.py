"""TOML v2: загрузка конфигурации (``load_config``) и дамп (``dump_toml``).

Формат (все таблицы, кроме ``extends``, необязательны)::

    extends = "gost_732_2017"            # пресет из реестра (имя или алиас) — обязателен
    [options]                            # kwargs билдера пресета: amendment_right_10mm = true
    [basics]                             # поля Basics: font_body, size_body_pt, dash = "–", ...
    [page] / [page.margins]              # страница
    [header_footer.page_number] / [header_footer.doc_code]
    [word]
    [styles.<ключ>] / [styles.<ключ>.run] / [styles.<ключ>.para]   # правка ЛЮБОГО стиля: абзацного, символьного
                                         # или табличного (ключ ищется именно в таком порядке); НОВЫЙ ключ создаёт
                                         # стиль и требует ``name`` и ``style_id``; ``type = "paragraph" |
                                         # "character" | "table"`` (по умолчанию paragraph)
    [styles.doc_defaults]                # RunProps docDefaults
    [numbering.<ключ>] / [[numbering.<ключ>.levels]]    # levels заменяют список целиком
    [elements.<spec>...]                 # любое поле cfg.elements, вложенно

Конвейер загрузки: ``get_preset(extends, Basics(**basics), **options)`` -> глубокое слияние остальных таблиц
поверх собранного конфига (словари сливаются, списки и скаляры заменяются) -> ``DocConfig.from_dict`` (строгая
проверка: неизвестный ключ -> ``ConfigError`` с точечным путём) -> ``validate()``.

Служебные значения: строка ``"@none"`` — это ``None`` (в TOML нет null); строка ``"@delete"`` в качестве значения
элемента словаря (стиль, схема нумерации, ключ ``list_style_map`` ...) удаляет этот элемент из конфига пресета.
Якоря табуляций — строки ``"@body_width"`` / ``"@body_center"`` / ``"@first_line"``.
"""

from __future__ import annotations

import copy
import dataclasses
import re
import tomllib
from pathlib import Path
from typing import Any

from ._serial import to_plain
from .basics import Basics
from .doc_config import DocConfig
from .errors import ConfigError, join_path

NONE_MARK = "@none"
DELETE_MARK = "@delete"

_TOP_KEYS = ("extends", "options", "basics", "page", "header_footer", "word", "styles", "numbering", "elements")
_PATCH_SECTIONS = ("page", "header_footer", "word", "styles", "numbering", "elements")
_STYLE_STORES = ("paragraph", "character", "table")

# --------------------------------------------------------------------------------------
# Загрузка
# --------------------------------------------------------------------------------------


def load_config(source: "str | Path | dict[str, Any]") -> DocConfig:
    """Загрузить конфигурацию TOML v2 из файла, текста TOML или уже разобранного словаря.

    ``str`` без ``=`` и перевода строки — путь к файлу, иначе — текст TOML; ``Path`` — путь;
    ``dict`` — результат ``tomllib.load``. Ошибки данных — ``ConfigError`` (с путём к ключу).
    """
    if isinstance(source, dict):
        data = copy.deepcopy(source)
    else:
        if isinstance(source, str) and ("\n" in source or "=" in source):
            text = source
            label = "<текст TOML>"
        else:
            path = Path(source)
            label = str(path)
            try:
                text = path.read_text(encoding="utf-8")
            except FileNotFoundError:
                raise ConfigError(f"файл конфигурации не найден: {path}") from None
            except OSError as exc:
                raise ConfigError(f"не удалось прочитать файл конфигурации {path}: {exc}") from None
        try:
            data = tomllib.loads(text)
        except tomllib.TOMLDecodeError as exc:
            raise ConfigError(f"некорректный TOML ({label}): {exc}") from None
    return _config_from_data(data)


def _config_from_data(data: dict[str, Any]) -> DocConfig:
    from .presets import get_preset

    for key in data:
        if key not in _TOP_KEYS:
            raise ConfigError(f"неизвестный ключ верхнего уровня (допустимые: {list(_TOP_KEYS)})", str(key))
    if "extends" not in data:
        raise ConfigError("обязательный ключ 'extends' (имя пресета) отсутствует", "extends")
    extends = data["extends"]
    if not isinstance(extends, str) or not extends.strip():
        raise ConfigError("ожидалась непустая строка с именем пресета", "extends")

    options = _table(data.get("options", {}), "options")
    basics_data = _table(data.get("basics", {}), "basics")
    patch = {k: data[k] for k in _PATCH_SECTIONS if k in data}
    for k in patch:
        _table(patch[k], k)

    valid = {f.name for f in dataclasses.fields(Basics)}
    for key in basics_data:
        if key not in valid:
            raise ConfigError(f"неизвестное поле Basics (допустимые: {sorted(valid)})", join_path("basics", key))
    try:
        basics = Basics(**_none_to_none(basics_data))
    except (ValueError, TypeError) as exc:
        raise ConfigError(str(exc), "basics") from None

    try:
        cfg = get_preset(extends, basics, **options)
    except ConfigError:
        raise
    except TypeError as exc:
        raise ConfigError(f"неверные options для пресета {extends!r}: {exc}", "options") from None

    patch = _none_to_none(patch)
    if "styles" in patch:
        patch["styles"] = _styles_user_to_plain(patch["styles"], cfg)
    merged = _merge(cfg.to_dict(), patch, "")
    try:
        result = DocConfig.from_dict(merged)
    except ConfigError as exc:
        raise ConfigError(exc.message, _user_path(exc.path)) from None
    try:
        result.validate()
    except ConfigError as exc:
        raise ConfigError(exc.message, _user_path(exc.path)) from None
    return result


def _table(value: Any, path: str) -> dict[str, Any]:
    if not isinstance(value, dict):
        raise ConfigError(f"ожидалась таблица, получено {type(value).__name__}", path)
    return value


def _none_to_none(value: Any) -> Any:
    """Заменить строку ``"@none"`` на ``None`` во всей структуре (ключи не трогаем)."""
    if isinstance(value, str):
        return None if value == NONE_MARK else value
    if isinstance(value, dict):
        return {k: _none_to_none(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_none_to_none(v) for v in value]
    return value


def _styles_user_to_plain(styles: dict[str, Any], cfg: DocConfig) -> dict[str, Any]:
    """``styles.<ключ>`` (пользовательская форма) -> ``{doc_defaults, paragraph, character, table}``."""
    out: dict[str, Any] = {}
    stores: dict[str, dict[str, Any]] = {s: {} for s in _STYLE_STORES}
    for key, val in styles.items():
        path = join_path("styles", key)
        if key == "doc_defaults":
            out["doc_defaults"] = val
            continue
        existing = next((s for s in _STYLE_STORES if key in getattr(cfg.styles, s)), None)
        if val == DELETE_MARK:
            if existing is None:
                raise ConfigError("нельзя удалить несуществующий стиль", path)
            stores[existing][key] = DELETE_MARK
            continue
        if not isinstance(val, dict):
            raise ConfigError(f"ожидалась таблица, получено {type(val).__name__}", path)
        body = dict(val)
        typ = body.pop("type", None)
        if typ is not None and typ not in _STYLE_STORES:
            raise ConfigError(f"допустимые значения {list(_STYLE_STORES)}, получено {typ!r}", join_path(path, "type"))
        if existing is not None:
            if typ is not None and typ != existing:
                raise ConfigError(f"стиль уже существует как {existing}-стиль, а type = {typ!r}", join_path(path, "type"))
            store = existing
        else:
            store = typ or "paragraph"
        stores[store][key] = body
    for s in _STYLE_STORES:
        if stores[s]:
            out[s] = stores[s]
    return out


def _merge(base: Any, patch: Any, path: str) -> Any:
    """Глубокое слияние plain-структур: словари сливаются, всё остальное (списки, скаляры) заменяется."""
    if isinstance(base, dict) and isinstance(patch, dict):
        out = dict(base)
        for key, val in patch.items():
            kpath = join_path(path, str(key))
            if isinstance(val, str) and val == DELETE_MARK:
                if key not in out:
                    raise ConfigError("нельзя удалить несуществующий ключ", kpath)
                del out[key]
            elif key in out:
                out[key] = _merge(out[key], val, kpath)
            else:
                out[key] = copy.deepcopy(val)
        return out
    return copy.deepcopy(patch)


_STORE_PREFIX = re.compile(r"^styles\.(?:paragraph|character|table)\.")


def _user_path(path: str) -> str:
    """Путь модели -> путь в TOML: ``styles.paragraph.k.run.x`` -> ``styles.k.run.x``."""
    return _STORE_PREFIX.sub("styles.", path)


# --------------------------------------------------------------------------------------
# Дамп
# --------------------------------------------------------------------------------------


def dump_toml(cfg: DocConfig, path: "str | Path | None" = None, *, diff_only: bool = False) -> str:
    """Сериализовать конфигурацию в TOML v2.

    ``diff_only=False`` — полный дамп: ``extends = cfg.name``, ``[options]``, ``[basics]`` и ВСЕ разделы (видны все
    значения). ``diff_only=True`` — только то, что отличается от свежей сборки
    ``get_preset(cfg.name, cfg.basics, **cfg.options)`` (и только непустые поля Basics, отличные от умолчаний).
    Гарантия: ``load_config(dump_toml(cfg)).to_dict() == cfg.to_dict()`` в обоих режимах. Возвращает текст;
    при ``path`` — дополнительно пишет файл (UTF-8, LF).
    """
    from .presets import get_preset

    cur = cfg.to_dict()
    fresh = get_preset(cfg.name, cfg.basics, **cfg.options).to_dict()

    basics = cur["basics"]
    if diff_only:
        default_basics = to_plain(Basics())
        basics = {k: v for k, v in basics.items() if _plain_diff(default_basics[k], v) is not _NOCHANGE}

    doc: dict[str, Any] = {"extends": cfg.name, "options": dict(cur["options"]), "basics": basics}

    skip = {"name", "basics", "options"}
    if diff_only:
        patch = _plain_diff(fresh, cur)
        patch = patch if isinstance(patch, dict) else {}
        for key in _PATCH_SECTIONS:
            if key in patch and key not in skip:
                doc[key] = patch[key]
    else:
        full = _with_deletes(cur, fresh)
        for key in _PATCH_SECTIONS:
            doc[key] = full[key]

    if isinstance(doc.get("styles"), dict):
        doc["styles"] = _styles_plain_to_user(doc["styles"])

    text = _HEADER + _write_document(doc)
    if path is not None:
        Path(path).write_text(text, encoding="utf-8", newline="\n")
    return text


_HEADER = (
    "# Конфигурация GostWriter (TOML v2). Загрузка: gostwriter.load_config(path).\n"
    '# "@none" — значение None; "@delete" — удалить элемент пресета.\n\n'
)

_NOCHANGE = object()


def _plain_diff(old: Any, new: Any) -> Any:
    """Патч, превращающий ``old`` в ``new`` при слиянии ``_merge``: словари — по ключам, остальное — целиком."""
    if isinstance(old, dict) and isinstance(new, dict):
        patch: dict[str, Any] = {}
        for k, v in new.items():
            if k in old:
                d = _plain_diff(old[k], v)
                if d is not _NOCHANGE:
                    patch[k] = d
            else:
                patch[k] = v
        for k in old:
            if k not in new:
                patch[k] = DELETE_MARK
        return patch if patch else _NOCHANGE
    if old is None or new is None:
        return _NOCHANGE if (old is None and new is None) else new
    if isinstance(old, bool) != isinstance(new, bool):
        return new
    return _NOCHANGE if old == new else new


def _with_deletes(cur: Any, fresh: Any) -> Any:
    """Копия ``cur`` с ``"@delete"`` для ключей словарей, которые есть в свежей сборке, но убраны пользователем."""
    if isinstance(cur, dict) and isinstance(fresh, dict):
        out = {k: _with_deletes(v, fresh[k]) if k in fresh else v for k, v in cur.items()}
        for k in fresh:
            if k not in cur:
                out[k] = DELETE_MARK
        return out
    return cur


def _styles_plain_to_user(styles: dict[str, Any]) -> dict[str, Any]:
    """``{doc_defaults, paragraph, character, table}`` -> ``{doc_defaults, <ключ>: {type?, ...}}``."""
    out: dict[str, Any] = {}
    if "doc_defaults" in styles:
        out["doc_defaults"] = styles["doc_defaults"]
    for store in _STYLE_STORES:
        for key, val in (styles.get(store) or {}).items():
            if isinstance(val, dict):
                out[key] = val if store == "paragraph" else {"type": store, **val}
            else:
                out[key] = val   # "@delete"
    return out


# ---- писатель TOML ----

_BARE_KEY = re.compile(r"[A-Za-z0-9_-]+")
_ESC = {"\\": "\\\\", '"': '\\"', "\n": "\\n", "\t": "\\t", "\r": "\\r", "\b": "\\b", "\f": "\\f"}
# Мелкие «листовые» таблицы, которые пишутся инлайном: Tab, BorderLine, CellMargins.
_INLINE_SHAPES = (
    frozenset({"kind", "pos", "leader"}),
    frozenset({"style", "size_eighths", "color", "space_pt"}),
    frozenset({"top", "bottom", "left", "right"}),
)


def _key(k: str) -> str:
    return k if _BARE_KEY.fullmatch(k) else _string(k)


def _string(s: str) -> str:
    out = []
    for ch in s:
        if ch in _ESC:
            out.append(_ESC[ch])
        elif ord(ch) < 0x20 or ord(ch) == 0x7F:
            out.append(f"\\u{ord(ch):04X}")
        else:
            out.append(ch)
    return '"' + "".join(out) + '"'


def _scalar(v: Any) -> str:
    if v is None:
        return _string(NONE_MARK)
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return repr(v)   # inf / nan — валидные литералы TOML; repr(float) даёт кратчайшую точную запись
    if isinstance(v, str):
        return _string(v)
    raise ConfigError(f"значение {v!r} ({type(v).__name__}) не сериализуется в TOML")


def _is_flat(d: dict) -> bool:
    return all(not isinstance(v, dict) and not _has_dict(v) for v in d.values())


def _has_dict(v: Any) -> bool:
    return isinstance(v, list) and any(isinstance(i, dict) or _has_dict(i) for i in v)


def _is_inline_table(v: Any) -> bool:
    return isinstance(v, dict) and bool(v) and _is_flat(v) and frozenset(v) in _INLINE_SHAPES


def _inline(v: Any) -> str:
    if isinstance(v, dict):
        return "{ " + ", ".join(f"{_key(str(k))} = {_inline(x)}" for k, x in v.items()) + " }" if v else "{}"
    if isinstance(v, list):
        return "[" + ", ".join(_inline(x) for x in v) + "]"
    return _scalar(v)


def _is_inline_value(v: Any) -> bool:
    """Пишется ли значение строкой ``key = value`` (иначе — таблица ``[path]`` / массив таблиц ``[[path]]``)."""
    if isinstance(v, dict):
        return _is_inline_table(v)
    if isinstance(v, list):
        if not v:
            return True
        if all(isinstance(i, dict) for i in v):
            return all(_is_inline_table(i) for i in v)
        return not _has_dict(v)
    return True


def _write_document(doc: dict[str, Any]) -> str:
    out: list[str] = []
    _write_table(out, (), doc, force_header=False)
    return "\n".join(out).rstrip("\n") + "\n"


def _write_table(out: list[str], path: tuple[str, ...], table: dict[str, Any], *, force_header: bool) -> None:
    inline_items = [(k, v) for k, v in table.items() if _is_inline_value(v)]
    sub_items = [(k, v) for k, v in table.items() if not _is_inline_value(v)]
    if path and (inline_items or force_header or not table):
        if out and out[-1] != "":
            out.append("")
        out.append("[" + ".".join(_key(p) for p in path) + "]")
    for k, v in inline_items:
        out.append(f"{_key(str(k))} = {_inline(v)}")
    for k, v in sub_items:
        sub = path + (str(k),)
        if isinstance(v, dict):
            _write_table(out, sub, v, force_header=(not v))
        else:  # список таблиц
            for item in v:
                if out and out[-1] != "":
                    out.append("")
                out.append("[[" + ".".join(_key(p) for p in sub) + "]]")
                _write_array_item(out, sub, item)


def _write_array_item(out: list[str], path: tuple[str, ...], item: dict[str, Any]) -> None:
    for k, v in item.items():
        if _is_inline_value(v):
            out.append(f"{_key(str(k))} = {_inline(v)}")
    for k, v in item.items():
        if _is_inline_value(v):
            continue
        sub = path + (str(k),)
        if isinstance(v, dict):
            _write_table(out, sub, v, force_header=(not v))
        else:
            for sub_item in v:
                out.append("")
                out.append("[[" + ".".join(_key(p) for p in sub) + "]]")
                _write_array_item(out, sub, sub_item)


__all__ = ["load_config", "dump_toml"]
