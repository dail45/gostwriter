"""Конфигурация GostWriter.

Пакет объединяет:

* НОВУЮ модель v2: ``DocConfig`` (``basics``, ``page``, ``header_footer``, ``word``, ``styles``, ``numbering``,
  ``elements``), ``Basics``, ``presets.gost_732_2017`` / ``presets.vkr_dik_2018`` / ``get_preset`` /
  ``register_preset``, TOML v2 (``load_config`` / ``dump_toml``);
* единицы измерения ``mm_to_dxa`` / ``cm_to_dxa`` и совместимое имя ``StyleConfig`` (= ``DocConfig``).
"""

from __future__ import annotations

from .basics import Basics
from .doc_config import DocConfig
from .elements import (
    AppendixSpec,
    CalloutSpec,
    CaptionSpec,
    CodeBlockSpec,
    ConversionSpec,
    DikLayout,
    Elements,
    ExampleSpec,
    ExplicationSpec,
    FigureSpec,
    FootnoteSpec,
    FormulaSpec,
    HeadingsSpec,
    LetterPolicy,
    ListKindSpec,
    ListPunctuation,
    ListsSpec,
    MarkupSpec,
    NirAbstractSpec,
    NirDefaults,
    NirExecutorsSpec,
    NirSpec,
    NirTermsSpec,
    NirTitlePageSpec,
    NoteSpec,
    Spacer,
    TableSpec,
    TocSpec,
)
from .errors import ConfigError
from .numbering import NumberingDef, NumberingLevel, nested_indent_dxa
from .page import DocCodeSpec, HeaderFooterSpec, Margins, PageConfig, PageNumberSpec, WordSettings
from .presets import (
    ENV_USER_PRESETS_DIR,
    PresetInfo,
    available_presets,
    get_preset,
    get_preset_info,
    install_preset_file,
    list_presets,
    refresh_presets,
    register_preset,
    remove_preset_file,
    scaffold_preset_file,
    user_presets_dir,
    validate_preset_file,
)
from .presets.gost_732_2017 import gost_732_2017
from .presets.vkr_dik_2018 import vkr_dik_2018
from .primitives import (
    ANCHOR_BODY_CENTER,
    ANCHOR_BODY_WIDTH,
    ANCHOR_FIRST_LINE,
    ANCHORS,
    BorderLine,
    DirectFormat,
    NumberingRef,
    ParaProps,
    RunProps,
    Tab,
)
from .styles import (
    BUILTIN_STYLE_KEYS,
    CHARACTER_STYLE_KEYS,
    PARAGRAPH_STYLE_KEYS,
    CellMargins,
    CharacterStyleDef,
    ParagraphStyleDef,
    StyleSheet,
    TableBorders,
    TableFormat,
)
from .toml_io import dump_toml, load_config
from .units import cm_to_dxa, mm_to_dxa

# Совместимое имя прежнего плоского StyleConfig.
StyleConfig = DocConfig

__all__ = [
    "StyleConfig", "cm_to_dxa", "mm_to_dxa",
    # модель v2
    "DocConfig", "Basics", "ConfigError", "Elements",
    "StyleSheet", "ParagraphStyleDef", "CharacterStyleDef", "TableFormat", "TableBorders", "CellMargins",
    "RunProps", "ParaProps", "Tab", "BorderLine", "DirectFormat", "NumberingRef",
    "ANCHORS", "ANCHOR_BODY_WIDTH", "ANCHOR_BODY_CENTER", "ANCHOR_FIRST_LINE",
    "NumberingDef", "NumberingLevel", "nested_indent_dxa",
    "PageConfig", "Margins", "HeaderFooterSpec", "PageNumberSpec", "DocCodeSpec", "WordSettings",
    "PARAGRAPH_STYLE_KEYS", "BUILTIN_STYLE_KEYS", "CHARACTER_STYLE_KEYS",
    "AppendixSpec", "CalloutSpec", "CaptionSpec", "CodeBlockSpec", "ConversionSpec", "DikLayout", "ExampleSpec",
    "ExplicationSpec", "FigureSpec", "FootnoteSpec", "FormulaSpec", "HeadingsSpec", "LetterPolicy",
    "ListKindSpec", "ListPunctuation", "ListsSpec", "MarkupSpec", "NirAbstractSpec", "NirDefaults", "NirExecutorsSpec",
    "NirSpec", "NirTermsSpec", "NirTitlePageSpec", "NoteSpec", "Spacer", "TableSpec", "TocSpec",
    # пресеты
    "presets", "PresetInfo", "ENV_USER_PRESETS_DIR",
    "available_presets", "list_presets", "get_preset", "get_preset_info",
    "register_preset", "refresh_presets", "user_presets_dir",
    "validate_preset_file", "install_preset_file", "remove_preset_file", "scaffold_preset_file",
    "gost_732_2017", "vkr_dik_2018",
    # TOML v2
    "load_config", "dump_toml",
]

from . import presets  # noqa: E402  (подпакет как атрибут: gostwriter.config.presets.gost_732_2017(...))
