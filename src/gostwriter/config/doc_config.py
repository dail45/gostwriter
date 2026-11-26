"""DocConfig — корневой объект конфигурации документа (стили, нумерация, страница, elements).

Контракт для setup/ и authoring/:

* ``cfg.name`` — имя пресета ("gost_732_2017" / "vkr" / пользовательское); ``cfg.options`` — параметры билдера
  (например ``{"amendment_right_10mm": True}``), нужные ``with_basics`` для пересборки.
* ``cfg.basics`` — параметры, с которыми собран конфиг (справочно: значения уже развёрнуты в стили).
* ``cfg.styles`` — ``StyleSheet``; ``cfg.numbering`` — ``dict[str, NumberingDef]``; ``cfg.page``,
  ``cfg.header_footer``, ``cfg.word``, ``cfg.elements``.
* Производные свойства (не хранятся): ``body_width_mm``, ``body_width_dxa``, ``center_tab_dxa``, ``first_line_dxa``,
  ``nested_list_dxa``, ``dash_char``, ``range_dash_char``; ``resolve_anchor(value) -> int`` (dxa).
"""

from __future__ import annotations

import copy
import dataclasses
from dataclasses import dataclass, field
from typing import Any

from ._serial import apply_diff, from_plain, iter_refs, structural_diff, to_plain
from .basics import Basics
from .elements import Elements
from .errors import ConfigError, join_path
from .numbering import NumberingDef
from .page import HeaderFooterSpec, PageConfig, WordSettings
from .primitives import ANCHORS, ANCHOR_BODY_CENTER, ANCHOR_BODY_WIDTH, ANCHOR_FIRST_LINE
from .styles import StyleSheet
from .units import cm_to_dxa, mm_to_dxa


@dataclass
class DocConfig:
    """Полная конфигурация документа. Изменяемый dataclass: правьте поля напрямую, ``copy()`` — глубокая копия."""

    name: str
    basics: Basics = field(default_factory=Basics)
    page: PageConfig = field(default_factory=PageConfig)
    header_footer: HeaderFooterSpec = field(default_factory=HeaderFooterSpec)
    word: WordSettings = field(default_factory=WordSettings)
    styles: StyleSheet = field(default_factory=StyleSheet)
    numbering: dict[str, NumberingDef] = field(default_factory=dict)
    elements: Elements = field(default_factory=Elements)
    options: dict[str, Any] = field(default_factory=dict)

    # ---- производные величины ----

    @property
    def dash_char(self) -> str:
        """Символ тире для текстов, списков и подписей."""
        return str(self.basics.dash)

    @property
    def range_dash_char(self) -> str:
        """Символ тире для числовых интервалов."""
        return str(self.basics.range_dash)

    @property
    def body_width_mm(self) -> float:
        """Ширина полосы набора, мм."""
        m = self.page.margins
        return self.page.width_mm - m.left_mm - m.right_mm - m.gutter_mm

    @property
    def body_width_dxa(self) -> int:
        """Ширина полосы набора, dxa."""
        return mm_to_dxa(self.body_width_mm)

    @property
    def center_tab_dxa(self) -> int:
        """Центр полосы набора, dxa."""
        return round(self.body_width_dxa / 2.0)

    @property
    def first_line_dxa(self) -> int:
        """Абзацный отступ, dxa."""
        return cm_to_dxa(self.basics.first_line_cm)

    @property
    def nested_list_dxa(self) -> int:
        """Отступ вложенного перечисления, dxa."""
        return cm_to_dxa(self.basics.nested_list_cm)

    def resolve_anchor(self, value: float | int | str) -> int:
        """Развернуть позицию в dxa: якорь (``"@body_width"``, ``"@body_center"``, ``"@first_line"``) или число — см.

        Целочисленная математика идентична историческим ``body_width_dxa`` / ``center_tab_dxa`` / ``first_line_dxa``.
        """
        if isinstance(value, str):
            if value == ANCHOR_BODY_WIDTH:
                return self.body_width_dxa
            if value == ANCHOR_BODY_CENTER:
                return self.center_tab_dxa
            if value == ANCHOR_FIRST_LINE:
                return self.first_line_dxa
            raise ConfigError(f"неизвестный якорь {value!r}; допустимые: {list(ANCHORS)}")
        return cm_to_dxa(float(value))

    # ---- копирование и сериализация ----

    def copy(self) -> "DocConfig":
        """Глубокая независимая копия."""
        return copy.deepcopy(self)

    def to_dict(self) -> dict[str, Any]:
        """Стабильный JSON-совместимый дамп (enum -> value, tuple -> list, порядок полей/ключей сохранён)."""
        return to_plain(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DocConfig":
        """Собрать из ``to_dict()``; неизвестные ключи и неверные типы -> ``ConfigError`` с путём."""
        return from_plain(cls, data)

    def finalized(self) -> "DocConfig":
        """Копия с пересобранными производными данными: встроенные Heading 1..9 заново выводятся из heading_N,
        уровни нумерации заголовков (выравнивание и абзацный отступ уровня 0, отступ остальных) — из heading_1 и
        ``basics``; порядок стилей приводится к порядку создания. Исходный объект не меняется. Именно из этой копии
        ``setup_document`` пишет styles.xml / numbering.xml."""
        from .presets._common import finalize

        out = self.copy()
        finalize(out)
        return out

    # ---- пересборка при смене Basics ----

    def with_basics(self, **changes: Any) -> "DocConfig":
        """Новый конфиг с изменёнными Basics и сохранёнными правками пользователя.

        Без журнала: (1) сборка пресета со СТАРЫМИ basics, (2) структурный diff «свежая сборка -> текущий
        конфиг» (рекурсия по dataclass/dict/list, путь-ориентированный), (3) сборка пресета с НОВЫМИ basics и
        применение diff поверх. Пресет берётся из реестра по ``self.name`` с параметрами ``self.options``.
        """
        from .presets import get_preset

        try:
            new_basics = dataclasses.replace(self.basics, **changes)
        except TypeError as exc:
            raise ConfigError(str(exc), "basics") from None
        old_fresh = get_preset(self.name, self.basics, **self.options)
        skip = {("attr", "basics"), ("attr", "name"), ("attr", "options")}
        ops = [op for op in structural_diff(old_fresh, self) if op[0][:1] and op[0][0] not in skip]
        new_fresh = get_preset(self.name, new_basics, **self.options)
        apply_diff(new_fresh, ops)
        new_fresh.basics = new_basics
        return new_fresh

    # ---- проверка ----

    def validate(self) -> None:
        """Проверить согласованность; первая найденная проблема -> ``ConfigError`` с точечным путём."""
        if not self.name:
            raise ConfigError("имя конфигурации не задано", "name")

        # numbering
        seen_ids: dict[int, str] = {}
        for nkey, ndef in self.numbering.items():
            npath = join_path("numbering", nkey)
            if not ndef.levels:
                raise ConfigError("список уровней не может быть пустым", join_path(npath, "levels"))
            if ndef.abstract_id in seen_ids:
                raise ConfigError(
                    f"abstract_id {ndef.abstract_id} уже занят схемой {seen_ids[ndef.abstract_id]!r}",
                    join_path(npath, "abstract_id"),
                )
            seen_ids[ndef.abstract_id] = nkey

        # циклы base
        for kind, store in (("paragraph", self.styles.paragraph), ("character", self.styles.character)):
            for key in store:
                seen: list[str] = []
                cur: str | None = key
                while cur is not None:
                    if cur in seen:
                        raise ConfigError(
                            f"цикл в цепочке base: {' -> '.join(seen + [cur])}",
                            f"styles.{kind}.{key}.base",
                        )
                    seen.append(cur)
                    node = store.get(cur)
                    if node is None:
                        break  # отсутствие base сообщит проверка ссылок ниже
                    cur = node.base

        # ссылки на ключи
        for root, obj in (
            ("styles", self.styles),
            ("numbering", self.numbering),
            ("header_footer", self.header_footer),
            ("elements", self.elements),
        ):
            for path, kind, value in iter_refs(obj, root):
                self._check_ref(path, kind, value)

        # уровни нумерации у стилей
        for key, st in self.styles.paragraph.items():
            ref = st.numbering
            if ref is None:
                continue
            ndef = self.numbering.get(ref.numbering)
            if ndef is not None and not (0 <= ref.level < len(ndef.levels)):
                raise ConfigError(
                    f"уровень {ref.level} вне диапазона 0..{len(ndef.levels) - 1} схемы {ref.numbering!r}",
                    f"styles.paragraph.{key}.numbering.level",
                )

        # якоря табуляций
        for key, st in self.styles.paragraph.items():
            for i, tab in enumerate(st.para.tabs or []):
                if isinstance(tab.pos, str) and tab.pos not in ANCHORS:
                    raise ConfigError(
                        f"неизвестный якорь {tab.pos!r}; допустимые: {list(ANCHORS)}",
                        f"styles.paragraph.{key}.para.tabs[{i}].pos",
                    )
        if isinstance(self.word.default_tab, str) and self.word.default_tab not in ANCHORS:
            raise ConfigError(f"неизвестный якорь {self.word.default_tab!r}", "word.default_tab")

        if not self.elements.headings.levels:
            raise ConfigError("список уровней заголовков не может быть пустым", "elements.headings.levels")

        markup = self.elements.markup
        if markup.numbering not in ("continuous", "by_section"):
            raise ConfigError(
                f"допустимы значения 'continuous' и 'by_section', получено {markup.numbering!r}",
                "elements.markup.numbering",
            )
        if not isinstance(markup.number_sep, str) or not markup.number_sep:
            raise ConfigError("разделитель номера должен быть непустой строкой", "elements.markup.number_sep")

    def _check_ref(self, path: str, kind: str, value: Any) -> None:
        if value is None:
            return
        if kind == "paragraph":
            if value == "self" and path.endswith(".next"):
                return
            ok = value in self.styles.paragraph
        elif kind == "character":
            ok = value in self.styles.character
        elif kind == "table":
            ok = value in self.styles.table
        elif kind == "numbering":
            ok = value in self.numbering
        else:  # pragma: no cover - защита от опечатки в metadata
            raise ConfigError(f"неизвестный вид ссылки {kind!r}", path)
        if not ok:
            raise ConfigError(f"ключ {value!r} не найден среди {kind}-ключей", path)


__all__ = ["DocConfig"]
