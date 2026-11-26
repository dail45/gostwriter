"""Тесты фазы 6: исправления несоответствий из docs/design/config_v2_plan.md, раздел 12."""

from __future__ import annotations

import pytest
from docx.oxml.ns import qn

from gostwriter import add_example, add_note, add_table, create_document, get_preset
from gostwriter.config import Basics
from gostwriter.config.presets._common import build_elements
from gostwriter.enums import StandardPreset

PRESETS = [StandardPreset.GOST_732_2017, StandardPreset.VKR_DIK_2018]


def _header_flags(doc) -> list[bool]:
    tbl = doc.raw_doc.tables[-1]
    return [tr._tr.trPr is not None and tr._tr.trPr.find(qn("w:tblHeader")) is not None for tr in tbl.rows]


def _table(doc, header_rows_count="__default__"):
    kwargs = {} if header_rows_count == "__default__" else {"header_rows_count": header_rows_count}
    add_table(
        doc,
        [["A", "B"], ["a", "b"], ["c", "d"]],
        [["1", "2"], ["3", "4"]],
        [40.0, 40.0],
        **kwargs,
    )


def test_header_rows_count_default_repeats_all_header_rows():
    doc = create_document(StandardPreset.GOST_732_2017)
    _table(doc)
    assert _header_flags(doc) == [True, True, True, False, False]


@pytest.mark.parametrize(("count", "expected"), [(None, 3), (1, 1), (2, 2), (3, 3), (10, 3), (0, 0)])
def test_header_rows_count_limits_repeat_flag(count, expected):
    doc = create_document(StandardPreset.GOST_732_2017)
    _table(doc, count)
    flags = _header_flags(doc)
    assert flags == [True] * expected + [False] * (5 - expected)


@pytest.mark.parametrize("preset", PRESETS)
def test_example_last_item_spacing_matches_note(preset):
    cfg = get_preset(preset)
    assert cfg.elements.example.last_item_space_after_pt == cfg.elements.note.last_item_space_after_pt == 6.0
    doc = create_document(preset)
    for add in (add_example, add_note):
        last = add(doc, ["первый", "второй"])[-1]
        assert last._p.pPr.find(qn("w:spacing")).get(qn("w:after")) == "120"


def test_example_label_has_no_letter_spacing_in_vkr_but_note_has():
    cfg = get_preset(StandardPreset.VKR_DIK_2018)
    assert cfg.elements.example.label_char_style is None
    assert cfg.elements.note.label_char_style == "letter_spaced"
    assert cfg.elements.figure.caption.label_char_style is None
    assert cfg.elements.table.caption.label_char_style == "letter_spaced"


@pytest.mark.parametrize("preset", PRESETS)
def test_create_document_ignores_cwd_config_toml(preset, tmp_path, monkeypatch):
    (tmp_path / "config.toml").write_text("this is [not valid = toml\n[[[", encoding="utf-8")
    monkeypatch.chdir(tmp_path)
    doc = create_document(preset)
    assert doc.config.name == preset.value
    default_doc = create_document()
    assert default_doc.config.name == StandardPreset.GOST_732_2017.value


def test_default_preset_is_gost_everywhere(tmp_path):
    from gostwriter import open_document

    path = tmp_path / "x.docx"
    create_document(StandardPreset.VKR_DIK_2018).save(path)
    assert create_document().config.name == StandardPreset.GOST_732_2017.value
    assert open_document(path).config.name == StandardPreset.GOST_732_2017.value


def test_formula_omml_defaults_follow_basics():
    el = build_elements(Basics())
    assert el.formula.omml_size_half_points == 28
    assert el.formula.omml_font == "Cambria Math"
    el12 = build_elements(Basics(size_body_pt=12.0, font_math="STIX Two Math"))
    assert el12.formula.omml_size_half_points == 24
    assert el12.formula.omml_font == "STIX Two Math"
    assert build_elements(Basics(size_body_pt=11.5)).formula.omml_size_half_points == 23


@pytest.mark.parametrize("preset", PRESETS)
def test_preset_formula_omml_defaults_unchanged(preset):
    cfg = get_preset(preset)
    assert cfg.elements.formula.omml_size_half_points == 28
    assert cfg.elements.formula.omml_font == "Cambria Math"


def test_generator_missing_config_path_is_clean_system_exit(tmp_path):
    from generators._config import config_from_file

    missing = tmp_path / "nope.toml"
    with pytest.raises(SystemExit) as exc:
        config_from_file(missing)
    assert "не найден" in str(exc.value)

    bad = tmp_path / "bad.toml"
    bad.write_text("[[[", encoding="utf-8")
    with pytest.raises(SystemExit) as exc2:
        config_from_file(bad)
    assert "TOML" in str(exc2.value)


def test_generator_amendment_override_with_cwd_config_toml(tmp_path, monkeypatch):
    from generators._config import apply_overrides

    (tmp_path / "config.toml").write_text("junk = [", encoding="utf-8")
    monkeypatch.chdir(tmp_path)
    cfg = apply_overrides(get_preset(StandardPreset.GOST_732_2017), amendment_right_10mm=True)
    assert cfg.page.margins.right_mm == 10.0
    assert cfg.options["amendment_right_10mm"] is True
