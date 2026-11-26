"""Тесты модели конфигурации v2 (DocConfig, Basics, билдеры пресетов, with_basics, реестр)."""

from __future__ import annotations

import json

import pytest

from gostwriter.config import (
    Basics,
    ConfigError,
    DocConfig,
    NumberingRef,
    ParagraphStyleDef,
    StyleSheet,
    available_presets,
    get_preset,
    register_preset,
)
from gostwriter.config import presets
from gostwriter.config.primitives import RunProps
from gostwriter.config.units import cm_to_dxa
from gostwriter.enums import (
    BuiltinParagraphStyle,
    CharacterStyle,
    ParagraphStyle,
    StandardPreset,
    CHARACTER_STYLE_IDS,
    PARAGRAPH_STYLE_IDS,
)

def _build_new(name: str, basics_kw: dict, opts: dict | None = None) -> DocConfig:
    return get_preset(name, Basics(**basics_kw) if basics_kw else None, **(opts or {}))


# ---------------------------------------------------------------------------------------------
# Сборка, validate, round-trip, copy
# ---------------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
def test_presets_build_validate_roundtrip_copy(name):
    cfg = get_preset(name)
    cfg.validate()
    assert cfg.name == name

    plain = cfg.to_dict()
    json.dumps(plain)  # JSON-совместимо
    assert DocConfig.from_dict(json.loads(json.dumps(plain))) == cfg
    assert cfg.to_dict() == plain  # стабильность

    clone = cfg.copy()
    assert clone == cfg and clone is not cfg
    clone.styles.update("heading_1", run={"size_pt": 99})
    clone.elements.table.caption.label = "X"
    clone.numbering["list_dash"].levels[0].left_dxa = 12345
    assert cfg.styles["heading_1"].run.size_pt == 14.0
    assert cfg.elements.table.caption.label == "Таблица"
    assert cfg.numbering["list_dash"].levels[0].left_dxa != 12345


def test_amendment_option_and_direct_builders():
    cfg = presets.gost_732_2017(amendment_right_10mm=True)
    assert cfg.page.margins.right_mm == 10.0 and cfg.options == {"amendment_right_10mm": True}
    assert presets.gost_732_2017().page.margins.right_mm == 15.0
    assert get_preset("gost_732_2017", amendment_right_10mm=True) == cfg
    assert get_preset(StandardPreset.VKR_DIK_2018) == presets.vkr_dik_2018()
    assert get_preset("dik") == presets.vkr_dik_2018()  # алиас
    assert set(available_presets()) >= {"gost_732_2017", "vkr"}


def test_validate_reports_dotted_paths():
    cfg = get_preset("vkr")
    cfg.elements.table.header_style = "no_such_style"
    with pytest.raises(ConfigError) as ei:
        cfg.validate()
    assert ei.value.path == "elements.table.header_style"

    cfg = get_preset("vkr")
    cfg.styles.paragraph["point"].base = "heading_3"
    cfg.styles.paragraph["heading_3"].base = "point"
    with pytest.raises(ConfigError, match="цикл"):
        cfg.validate()

    cfg = get_preset("vkr")
    cfg.styles.paragraph["list_dash"].numbering = NumberingRef("missing", 0)
    with pytest.raises(ConfigError) as ei:
        cfg.validate()
    assert "list_dash" in ei.value.path

    cfg = get_preset("vkr")
    cfg.numbering["list_dash"].levels = []
    with pytest.raises(ConfigError) as ei:
        cfg.validate()
    assert ei.value.path == "numbering.list_dash.levels"

    cfg = get_preset("vkr")
    cfg.styles.paragraph["formula"].para.tabs[0].pos = "@nowhere"
    with pytest.raises(ConfigError):
        cfg.validate()


def test_from_dict_rejects_unknown_keys():
    plain = get_preset("vkr").to_dict()
    plain["styles"]["paragraph"]["heading_1"]["run"]["bogus"] = 1
    with pytest.raises(ConfigError) as ei:
        DocConfig.from_dict(plain)
    assert ei.value.path.endswith("heading_1.run.bogus")


# ---------------------------------------------------------------------------------------------
# StyleSheet API и таблица enum -> ключ
# ---------------------------------------------------------------------------------------------


def test_stylesheet_keys_enum_and_names():
    cfg = get_preset("vkr")
    sheet = cfg.styles
    for pstyle in ParagraphStyle:
        st = sheet[pstyle]
        assert st.name == pstyle.value and st.style_id == PARAGRAPH_STYLE_IDS[pstyle], pstyle
        assert sheet.paragraph[sheet.key_of(pstyle)] is st
    for cstyle in CharacterStyle:
        st = sheet[cstyle]
        assert st.name == cstyle.value and st.style_id == CHARACTER_STYLE_IDS[cstyle]
    for n in range(1, 10):
        b = sheet[getattr(BuiltinParagraphStyle, f"HEADING_{n}")]
        assert (b.name, b.style_id, b.builtin) == (f"Heading {n}", f"Heading{n}", True)
        assert sheet.key_of(getattr(BuiltinParagraphStyle, f"HEADING_{n}")) == f"builtin_heading_{n}"
    for n in range(1, 5):
        assert sheet[getattr(BuiltinParagraphStyle, f"TOC_{n}")].name == f"toc {n}"
    assert sheet[BuiltinParagraphStyle.FOOTNOTE_TEXT].name == "Footnote Text"
    assert sheet.key_of(ParagraphStyle.NO_INDENT) == "no_indent"
    assert sheet.key_of("Normal") == "normal" and sheet.key_of("обычный") == "normal"
    assert sheet.key_of("Табличный (шапка)") == "table_header"
    with pytest.raises(KeyError):
        sheet["nope"]
    assert sheet.get("nope") is None and "heading_1" in sheet and ParagraphStyle.HEADING_1 in sheet


def test_stylesheet_update_derive_remove_resolved():
    cfg = get_preset("vkr")
    sheet = cfg.styles
    sheet.update("heading_2", run={"size_pt": 15}, para={"space_before_pt": 3}, priority=77)
    assert sheet["heading_2"].run.size_pt == 15 and sheet["heading_2"].para.space_before_pt == 3
    assert sheet["heading_2"].priority == 77
    with pytest.raises(ConfigError):
        sheet.update("heading_2", run={"nonexistent": 1})
    sheet.derive("heading_2", "quote", name="Цитата", style_id="GostQuote", run={"italic": True}, para={"left_cm": 2.0})
    assert sheet["quote"].run.italic is True and sheet["quote"].run.size_pt == 15
    assert sheet["quote"].para.left_cm == 2.0 and sheet["heading_2"].para.left_cm == 0.0
    cfg.validate()
    sheet.remove("quote")
    assert "quote" not in sheet
    with pytest.raises(ConfigError):
        sheet.add("heading_1", ParagraphStyleDef(name="x", style_id="x"))

    # resolved: None-поля заполняются по цепочке base, numbering — от родителя (POINT наследует H3)
    point = sheet.resolved("point")
    assert point.numbering == sheet["heading_3"].numbering
    custom = ParagraphStyleDef(name="Y", style_id="Y", base="note", run=RunProps(italic=True))
    sheet.add("y", custom)
    r = sheet.resolved("y")
    assert r.run.italic is True and r.run.font == "Times New Roman" and r.para.space_before_pt == 6.0
    assert sheet["y"].run.font is None  # исходное не изменено


# Абсолютные значения якорей (целочисленная арифметика dxa): (body_width, body_center, first_line, body_width_mm)
ANCHOR_LITERALS = {
    "gost_732_2017": (9354, 4677, 709, 165.0),
    "vkr": (9921, 4960, 709, 175.0),
}


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
def test_anchor_literal_values(name):
    width, center, first_line, width_mm = ANCHOR_LITERALS[name]
    cfg = get_preset(name)
    assert cfg.resolve_anchor("@body_width") == width == cfg.body_width_dxa
    assert cfg.resolve_anchor("@body_center") == center == cfg.center_tab_dxa
    assert cfg.resolve_anchor("@first_line") == first_line == cfg.first_line_dxa == 709
    assert cfg.body_width_mm == width_mm
    formula = cfg.styles["formula"].para.tabs
    assert [(t.kind, cfg.resolve_anchor(t.pos)) for t in formula] == [("center", center), ("right", width)]
    assert cfg.word.default_tab == "@first_line"
    with pytest.raises(ConfigError):
        cfg.resolve_anchor("@oops")


# ---------------------------------------------------------------------------------------------
# Структура пресетов: нумерация, оглавление, листинг, экспликация, шифр
# ---------------------------------------------------------------------------------------------

LIST_KEYS = ("list_dash", "list_alpha", "list_digit")
ZERO_INDENTS = [(0, 709), (0, 992), (0, 1275)]
STAIRCASE_INDENTS = [(0, 709), (709, 709), (1418, 709)]


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
@pytest.mark.parametrize(
    "basics_kw,indents",
    [({}, ZERO_INDENTS), ({"nested_list_mode": "staircase"}, STAIRCASE_INDENTS)],
    ids=["zero", "staircase"],
)
def test_list_numbering_indents_literal(name, basics_kw, indents):
    cfg = _build_new(name, basics_kw)
    cfg.validate()
    for key in LIST_KEYS:
        levels = cfg.numbering[key].levels
        assert [(lvl.left_dxa, lvl.first_line_dxa) for lvl in levels] == indents, key


@pytest.mark.parametrize("name,basics_kw", [(n, kw) for n in ("gost_732_2017", "vkr") for kw in ({}, {"dash": "en"})])
def test_numbering_structure(name, basics_kw):
    cfg = _build_new(name, basics_kw)
    cfg.validate()
    p = cfg.styles.paragraph
    num = cfg.numbering
    assert [n.abstract_id for n in num.values()] == [1, 2, 3, 4, 5, 7]
    assert list(num) == ["headings", "headings_builtin", "list_dash", "list_alpha", "list_digit", "bibliography"]
    font = cfg.styles.doc_defaults.font
    for key in LIST_KEYS:
        levels = num[key].levels
        assert len(levels) == 3
        for lvl in levels:
            assert lvl.font == font and lvl.start == 1 and lvl.suffix == "space" and lvl.align == "left"
    assert [l.text for l in num["list_dash"].levels] == [cfg.dash_char] * 3
    assert all(l.fmt == "bullet" for l in num["list_dash"].levels)
    assert [(l.fmt, l.text) for l in num["list_alpha"].levels] == [("russianLower", f"%{i})") for i in (1, 2, 3)]
    assert [(l.fmt, l.text) for l in num["list_digit"].levels] == [("decimal", f"%{i})") for i in (1, 2, 3)]
    h1 = p["heading_1"].para
    for key, style_key in (("headings", "heading"), ("headings_builtin", "builtin_heading")):
        levels = num[key].levels
        assert len(levels) == 9
        assert levels[0].align == ("center" if h1.align == "center" else "left")
        assert levels[0].first_line_dxa == cm_to_dxa(h1.first_line_cm)
        assert all(l.align == "left" and l.first_line_dxa == 709 for l in levels[1:])
        assert [l.text for l in levels] == [".".join(f"%{k + 1}" for k in range(i + 1)) for i in range(9)]
        assert [l.style for l in levels] == [f"{style_key}_{i}" for i in range(1, 10)]
        assert all(l.left_dxa == 0 and l.fmt == "decimal" for l in levels)
    bib = num["bibliography"]
    assert bib.multilevel is False and len(bib.levels) == 1
    assert (bib.levels[0].fmt, bib.levels[0].text, bib.levels[0].style) == ("decimal", "%1.", "bibliography")
    assert bib.levels[0].first_line_dxa == 709
    assert num["headings"].match_style_ids == ["VkrH1"] and num["list_digit"].match_style_ids == []


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
def test_preset_layout_literals(name):
    cfg = get_preset(name)
    p = cfg.styles.paragraph
    gost = name == "gost_732_2017"

    # оглавление
    toc_expected = (
        [(0.0, 0.0), (1.25, -0.75), (2.05, -1.05), (2.85, -1.35)]
        if gost
        else [(0.0, 0.0), (0.5, 0.0), (1.0, 0.0), (1.5, 0.0)]
    )
    assert [(p[f"toc_{i}"].para.left_cm, p[f"toc_{i}"].para.first_line_cm) for i in range(1, 5)] == toc_expected
    for i in range(1, 5):
        tabs = p[f"toc_{i}"].para.tabs
        assert [(t.kind, cfg.resolve_anchor(t.pos), t.leader) for t in tabs] == [("right", cfg.body_width_dxa, "dot")]

    # листинг
    code = p["code_block"].para
    assert code.left_cm == code.right_cm == (0.0 if gost else 0.35)
    assert code.shading == (None if gost else "F7F7F7")
    if gost:
        assert code.borders is None
    else:
        assert set(code.borders) == {"top", "left", "bottom", "right"}
        assert all((b.style, b.size_eighths, b.color, b.space_pt) == ("single", 4, "B0B0B0", 4) for b in code.borders.values())

    # экспликация: ГОСТ - стиль с табуляциями, ВКР - стиль без отступов и режим dik_dynamic
    expl_style, expl_spec = p["explication"].para, cfg.elements.formula.explication
    if gost:
        assert expl_spec.mode == "tabs"
        assert (expl_style.left_cm, expl_style.right_cm, expl_style.first_line_cm) == (4.5, 0.0, -3.25)
        assert [(t.kind, t.pos) for t in expl_style.tabs] == [("left", 2.3), ("left", 3.8), ("left", 4.5)]
    else:
        assert expl_spec.mode == "dik_dynamic"
        assert expl_style.left_cm is None and expl_style.right_cm is None
        assert expl_style.first_line_cm is None and expl_style.tabs is None

    # шифр: только верхний колонтитул
    if gost:
        assert cfg.header_footer.page_number.where == "bottom" and cfg.header_footer.doc_code is None
    else:
        assert cfg.header_footer.page_number.where == "top"
        assert cfg.header_footer.doc_code.text == "41287462.ДП26.101201109 81"


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
def test_builtin_styles_are_data_not_special(name):
    cfg = get_preset(name)
    p = cfg.styles.paragraph
    for n in range(1, 10):
        custom, builtin = p[f"heading_{n}"], p[f"builtin_heading_{n}"]
        assert builtin.builtin and not custom.builtin
        assert builtin.run == custom.run and builtin.para == custom.para
        assert builtin.gallery is False and builtin.priority == 60 + n
        assert builtin.numbering == NumberingRef("headings_builtin", n - 1)
        assert custom.numbering == NumberingRef("headings", n - 1)
        assert custom.priority == (3, 4, 5, 6, 33, 34, 35, 36, 37)[n - 1]
    assert [p[f"toc_{i}"].priority for i in range(1, 5)] == [71, 72, 73, 74]
    assert p["footnote_text"].priority == 80 and p["footnote_text"].builtin
    assert p["point"].base == "heading_3" and p["point"].numbering is None and p["point"].para.outline_level == 9
    assert p["table_header"].base == "table_body"
    # порядок создания пользовательских стилей = исторический
    custom_keys = [k for k, v in p.items() if not v.builtin]
    assert custom_keys[:6] == ["normal", "no_indent", "heading_1", "heading_2", "heading_3", "heading_4"]
    assert custom_keys[-5:] == [f"heading_{i}" for i in range(5, 10)]


# ---------------------------------------------------------------------------------------------
# with_basics: структурный diff без журнала
# ---------------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
def test_with_basics_preserves_user_changes(name):
    cfg = get_preset(name)
    cfg.styles.update("heading_1", run={"size_pt": 16})
    cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"
    cfg.styles.add("quote", ParagraphStyleDef(name="Цитата", style_id="GostQuote", run=RunProps(italic=True)))
    cfg.numbering["list_dash"].levels[1].left_dxa = 1234

    new = cfg.with_basics(font_body="Arial")

    assert new.basics.font_body == "Arial" and cfg.basics.font_body == "Times New Roman"  # исходный не тронут
    assert new.styles["heading_1"].run.size_pt == 16  # правка сохранена
    assert new.styles["heading_1"].run.font == "Arial"  # а новый шрифт применён
    assert new.elements.toc.heading == "ОГЛАВЛЕНИЕ"
    assert new.styles["quote"].run.italic is True and new.styles["quote"].run.font is None
    assert new.numbering["list_dash"].levels[1].left_dxa == 1234
    body_keys = ["normal", "no_indent", "heading_2", "point", "table_body", "table_header", "table_caption",
                 "list_dash", "list_alpha", "list_digit", "figure", "figure_caption", "formula", "explication",
                 "note", "example", "bibliography", "appendix", "appendix_title", "header", "heading_9",
                 "builtin_heading_1", "toc_1", "footnote_text"]
    for key in body_keys:
        assert new.styles[key].run.font == "Arial", key
    assert new.styles["code_block"].run.font == "Courier New"  # код не затронут
    assert new.styles.doc_defaults.font == "Arial"
    assert all(l.font == "Arial" for n in new.numbering.values() for l in n.levels)
    assert new.header_footer.page_number.font == "Arial" and new.elements.footnote.font == "Arial"
    new.validate()

    # без пользовательских правок результат равен свежей сборке с новыми basics
    fresh = get_preset(name)
    assert fresh.with_basics(font_body="Arial", size_body_pt=13.0) == get_preset(name, Basics(font_body="Arial", size_body_pt=13.0))


def test_with_basics_keeps_options_dash_and_nested_mode():
    cfg = presets.gost_732_2017(amendment_right_10mm=True)
    cfg.page.margins.top_mm = 22.0
    new = cfg.with_basics(dash="en", nested_list_mode="staircase")
    assert new.page.margins.right_mm == 10.0 and new.page.margins.top_mm == 22.0
    assert new.options == {"amendment_right_10mm": True}
    assert new.dash_char == "–"
    assert all(l.text == "–" for l in new.numbering["list_dash"].levels)
    assert new.numbering["list_dash"].levels[1].left_dxa == 709  # STAIRCASE: left = ilvl * first_line
    with pytest.raises(ConfigError):
        cfg.with_basics(no_such_basic=1)


# ---------------------------------------------------------------------------------------------
# Реестр
# ---------------------------------------------------------------------------------------------


def test_register_custom_preset():
    def my_uni(basics: Basics | None = None, *, extra_margin: float = 0.0):
        cfg = presets.gost_732_2017(basics)
        cfg.page.margins.left_mm += extra_margin
        cfg.styles.update("heading_1", run={"size_pt": 18})
        return cfg

    register_preset("my_uni_test", my_uni)
    try:
        assert "my_uni_test" in available_presets()
        with pytest.raises(ConfigError):
            register_preset("my_uni_test", my_uni)
        cfg = get_preset("my_uni_test", extra_margin=5.0)
        assert cfg.name == "my_uni_test" and cfg.options == {"extra_margin": 5.0}
        assert cfg.page.margins.left_mm == 35.0 and cfg.styles["heading_1"].run.size_pt == 18
        cfg.validate()
        # with_basics находит кастомный билдер по имени и параметрам
        new = cfg.with_basics(font_body="Arial")
        assert new.name == "my_uni_test" and new.page.margins.left_mm == 35.0
        assert new.styles["heading_1"].run.size_pt == 18 and new.styles["heading_1"].run.font == "Arial"
    finally:
        from gostwriter.config.presets import _REGISTRY

        _REGISTRY.pop("my_uni_test", None)
    with pytest.raises(ConfigError):
        get_preset("my_uni_test")


# --------------------------------------------------------------------------------------
# DocConfig.finalized() и data-driven setup
# --------------------------------------------------------------------------------------


@pytest.mark.parametrize("name", ["gost_732_2017", "vkr"])
def test_finalized_propagates_heading_edits_without_mutating_original(name):
    cfg = get_preset(name)
    cfg.styles.update("heading_1", run={"all_caps": True}, para={"align": "center", "first_line_cm": 2.5})
    before = cfg.to_dict()

    fin = cfg.finalized()

    # исходный объект не изменён
    assert cfg.to_dict() == before
    assert fin is not cfg
    assert cfg.styles.paragraph["builtin_heading_1"].para.first_line_cm != 2.5

    # встроенный Heading 1 следует за heading_1
    b1 = fin.styles.paragraph["builtin_heading_1"]
    assert b1.builtin and b1.name == "Heading 1"
    assert b1.para.align == "center" and b1.para.first_line_cm == 2.5
    assert b1.run.all_caps is True

    # нумерация заголовков следует за heading_1
    for key in ("headings", "headings_builtin"):
        lvl0 = fin.numbering[key].levels[0]
        assert lvl0.align == "center"
        assert lvl0.first_line_dxa == cm_to_dxa(2.5)
        assert fin.numbering[key].levels[1].first_line_dxa == cm_to_dxa(fin.basics.first_line_cm)
    # исходная нумерация не тронута
    assert cfg.numbering["headings"].levels[0].first_line_dxa != cm_to_dxa(2.5)


def test_finalized_is_idempotent():
    cfg = get_preset("gost_732_2017")
    assert cfg.finalized().to_dict() == cfg.finalized().finalized().to_dict()
    assert cfg.finalized().to_dict() == cfg.to_dict()


def test_setup_document_writes_from_finalized_and_stashes_caller_config():
    import docx
    from docx.oxml.ns import qn
    from gostwriter.setup import setup_document

    cfg = get_preset("gost_732_2017")
    cfg.styles.update("heading_1", para={"align": "center"})
    doc = docx.Document()
    ctx = setup_document(doc, cfg)

    assert doc._gostwriter_config is cfg and ctx.config is cfg
    assert doc.styles["Heading 1"].paragraph_format.alignment == 1  # CENTER
    assert set(ctx.numbering.num_id_map) == set(cfg.numbering)
    nid = ctx.numbering.new_restarted_num("list_digit", ilvl=0, start=3)
    num = [n for n in ctx.numbering.numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == str(nid)][0]
    assert num.find(qn("w:abstractNumId")).get(qn("w:val")) == str(cfg.numbering["list_digit"].abstract_id)
