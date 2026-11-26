"""Обобщённая сериализация dataclass-моделей конфигурации: to_plain / from_plain / structural diff.

Внутренний модуль: публичный контракт — методы ``to_dict`` / ``from_dict`` / ``with_basics``.
"""

from __future__ import annotations

import copy
import dataclasses
import types
import typing
from enum import Enum
from typing import Any, Iterator, Literal, Union

from .errors import ConfigError, join_path

# --------------------------------------------------------------------------------------
# dataclass -> plain (JSON-совместимые dict / list / str / int / float / bool / None)
# --------------------------------------------------------------------------------------


def to_plain(obj: Any) -> Any:
    """Преобразовать модель в JSON-совместимую структуру (enum -> value, tuple -> list)."""
    if dataclasses.is_dataclass(obj) and not isinstance(obj, type):
        return {f.name: to_plain(getattr(obj, f.name)) for f in dataclasses.fields(obj)}
    if isinstance(obj, Enum):
        return obj.value
    if isinstance(obj, dict):
        return {str(k): to_plain(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [to_plain(v) for v in obj]
    if isinstance(obj, (set, frozenset)):
        return sorted(to_plain(v) for v in obj)
    return obj


# --------------------------------------------------------------------------------------
# plain -> dataclass (по аннотациям типов)
# --------------------------------------------------------------------------------------

_HINTS_CACHE: dict[type, dict[str, Any]] = {}


def _hints(cls: type) -> dict[str, Any]:
    cached = _HINTS_CACHE.get(cls)
    if cached is None:
        cached = typing.get_type_hints(cls)
        _HINTS_CACHE[cls] = cached
    return cached


def _is_union(origin: Any) -> bool:
    return origin is Union or origin is types.UnionType


def from_plain(tp: Any, data: Any, path: str = "") -> Any:
    """Собрать значение типа ``tp`` из plain-структуры; ошибки -> ``ConfigError`` с путём."""
    if tp is Any:
        return copy.deepcopy(data)
    if tp is type(None):
        if data is not None:
            raise ConfigError(f"ожидалось null, получено {data!r}", path)
        return None

    origin = typing.get_origin(tp)
    args = typing.get_args(tp)

    if _is_union(origin):
        if data is None and type(None) in args:
            return None
        errors: list[ConfigError] = []
        for arg in args:
            if arg is type(None):
                continue
            if not _union_arm_matches(arg, data):
                continue
            try:
                return from_plain(arg, data, path)
            except ConfigError as exc:
                errors.append(exc)
        if errors:
            raise errors[0]
        raise ConfigError(f"значение {data!r} не подходит ни к одному из типов {args}", path)

    if origin is Literal:
        if data not in args:
            raise ConfigError(f"допустимые значения {list(args)}, получено {data!r}", path)
        return data

    if origin in (list, typing.List):
        if not isinstance(data, (list, tuple)):
            raise ConfigError(f"ожидался список, получено {type(data).__name__}", path)
        (item_tp,) = args or (Any,)
        return [from_plain(item_tp, v, join_path(path, i)) for i, v in enumerate(data)]

    if origin in (tuple, typing.Tuple):
        if not isinstance(data, (list, tuple)):
            raise ConfigError(f"ожидался список, получено {type(data).__name__}", path)
        if len(args) == 2 and args[1] is Ellipsis:
            return tuple(from_plain(args[0], v, join_path(path, i)) for i, v in enumerate(data))
        if args and len(args) != len(data):
            raise ConfigError(f"ожидалось {len(args)} элементов, получено {len(data)}", path)
        if not args:
            return tuple(data)
        return tuple(from_plain(a, v, join_path(path, i)) for i, (a, v) in enumerate(zip(args, data)))

    if origin in (dict, typing.Dict):
        if not isinstance(data, dict):
            raise ConfigError(f"ожидался словарь, получено {type(data).__name__}", path)
        key_tp, val_tp = args if args else (str, Any)
        return {
            from_plain(key_tp, k, join_path(path, str(k))): from_plain(val_tp, v, join_path(path, str(k)))
            for k, v in data.items()
        }

    if isinstance(tp, type):
        if issubclass(tp, Enum):
            try:
                return tp(data)
            except ValueError:
                raise ConfigError(f"недопустимое значение {data!r} для {tp.__name__}", path) from None
        if dataclasses.is_dataclass(tp):
            return _build_dataclass(tp, data, path)
        if tp is bool:
            if not isinstance(data, bool):
                raise ConfigError(f"ожидалось bool, получено {data!r}", path)
            return data
        if tp is int:
            if isinstance(data, bool) or not isinstance(data, int):
                raise ConfigError(f"ожидалось целое число, получено {data!r}", path)
            return data
        if tp is float:
            if isinstance(data, bool) or not isinstance(data, (int, float)):
                raise ConfigError(f"ожидалось число, получено {data!r}", path)
            return float(data)
        if tp is str:
            if not isinstance(data, str):
                raise ConfigError(f"ожидалась строка, получено {data!r}", path)
            return data
    raise ConfigError(f"неподдерживаемый тип {tp!r}", path)


def _union_arm_matches(arm: Any, data: Any) -> bool:
    """Грубая предварительная проверка ветки Union по типу данных (чтобы выбрать верную)."""
    origin = typing.get_origin(arm)
    if origin is Literal:
        return data in typing.get_args(arm)
    if origin in (list, tuple, typing.List, typing.Tuple):
        return isinstance(data, (list, tuple))
    if origin in (dict, typing.Dict):
        return isinstance(data, dict)
    if isinstance(arm, type):
        if dataclasses.is_dataclass(arm):
            return isinstance(data, dict)
        if issubclass(arm, Enum):
            return True
        if arm is bool:
            return isinstance(data, bool)
        if arm is int:
            return isinstance(data, int) and not isinstance(data, bool)
        if arm is float:
            return isinstance(data, (int, float)) and not isinstance(data, bool)
        if arm is str:
            return isinstance(data, str)
    return True


def _build_dataclass(cls: type, data: Any, path: str) -> Any:
    if not isinstance(data, dict):
        raise ConfigError(f"ожидался словарь для {cls.__name__}, получено {type(data).__name__}", path)
    hints = _hints(cls)
    known = {f.name: f for f in dataclasses.fields(cls) if f.init}
    for key in data:
        if key not in known:
            raise ConfigError(f"неизвестный ключ {key!r} в {cls.__name__}", join_path(path, key))
    kwargs: dict[str, Any] = {}
    for name, f in known.items():
        if name in data:
            kwargs[name] = from_plain(hints[name], data[name], join_path(path, name))
        elif f.default is dataclasses.MISSING and f.default_factory is dataclasses.MISSING:
            raise ConfigError(f"обязательный ключ {name!r} отсутствует", join_path(path, name))
    return cls(**kwargs)


# --------------------------------------------------------------------------------------
# Обход ссылок на ключи (metadata={"ref": kind}) для validate()
# --------------------------------------------------------------------------------------


def iter_refs(obj: Any, path: str = "") -> Iterator[tuple[str, str, Any]]:
    """Перебрать (path, kind, value) для всех полей с ``metadata["ref"]`` (значения-списки раскрываются)."""
    if dataclasses.is_dataclass(obj) and not isinstance(obj, type):
        for f in dataclasses.fields(obj):
            value = getattr(obj, f.name)
            fpath = join_path(path, f.name)
            kind = f.metadata.get("ref") if f.metadata else None
            if kind is not None:
                if isinstance(value, (list, tuple)):
                    for i, v in enumerate(value):
                        yield join_path(fpath, i), kind, v
                elif isinstance(value, dict):
                    for k, v in value.items():
                        yield join_path(fpath, str(k)), kind, v
                else:
                    yield fpath, kind, value
            else:
                yield from iter_refs(value, fpath)
    elif isinstance(obj, dict):
        for k, v in obj.items():
            yield from iter_refs(v, join_path(path, str(k)))
    elif isinstance(obj, (list, tuple)):
        for i, v in enumerate(obj):
            yield from iter_refs(v, join_path(path, i))


# --------------------------------------------------------------------------------------
# Структурный diff / apply (для DocConfig.with_basics)
# --------------------------------------------------------------------------------------

_DELETE = object()


def structural_diff(old: Any, cur: Any, path: tuple = ()) -> list[tuple[tuple, Any]]:
    """Список операций ``(путь, новое_значение | _DELETE)``, превращающих ``old`` в ``cur``.

    Рекурсия идёт по dataclass (по именам полей), dict (по ключам) и list одинаковой длины
    (по индексам); списки разной длины, tuple и значения разных типов заменяются целиком.
    """
    ops: list[tuple[tuple, Any]] = []
    if dataclasses.is_dataclass(old) and dataclasses.is_dataclass(cur) and type(old) is type(cur):
        for f in dataclasses.fields(old):
            ops.extend(structural_diff(getattr(old, f.name), getattr(cur, f.name), path + (("attr", f.name),)))
        return ops
    if isinstance(old, dict) and isinstance(cur, dict):
        for k in cur:
            if k in old:
                ops.extend(structural_diff(old[k], cur[k], path + (("key", k),)))
            else:
                ops.append((path + (("key", k),), copy.deepcopy(cur[k])))
        for k in old:
            if k not in cur:
                ops.append((path + (("key", k),), _DELETE))
        return ops
    if isinstance(old, list) and isinstance(cur, list) and len(old) == len(cur):
        for i, (a, b) in enumerate(zip(old, cur)):
            ops.extend(structural_diff(a, b, path + (("idx", i),)))
        return ops
    if old != cur or type(old) is not type(cur):
        ops.append((path, copy.deepcopy(cur)))
    return ops


def apply_diff(root: Any, ops: list[tuple[tuple, Any]]) -> None:
    """Применить операции ``structural_diff`` к ``root`` на месте.

    Операция, путь которой в новой сборке не существует (например, стиль, пропавший из билдера), пропускается
    для замены вложенных полей и выполняется для добавления ключей словаря.
    """
    for path, value in ops:
        if not path:
            continue
        node = root
        ok = True
        for kind, key in path[:-1]:
            try:
                node = _step(node, kind, key)
            except (KeyError, IndexError, AttributeError):
                ok = False
                break
        if not ok:
            continue
        kind, key = path[-1]
        if kind == "attr":
            setattr(node, key, copy.deepcopy(value))
        elif kind == "key":
            if value is _DELETE:
                node.pop(key, None)
            else:
                node[key] = copy.deepcopy(value)
        elif kind == "idx":
            node[key] = copy.deepcopy(value)


def _step(node: Any, kind: str, key: Any) -> Any:
    if kind == "attr":
        return getattr(node, key)
    return node[key]
