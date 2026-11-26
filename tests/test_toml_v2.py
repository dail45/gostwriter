"""TOML v2: load_config / dump_toml, строгая валидация, CLI, воспроизведение golden-кейса из TOML."""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import pytest

import gostwriter
from gostwriter import create_document
from gostwriter.config import (
    Basics,
    BorderLine,
    CharacterStyleDef,
    ConfigError,
    DocConfig,
    ParaProps,
    ParagraphStyleDef,
    RunProps,
    TableFormat,
    Tab,
    dump_toml,
    get_preset,
    load_config,
)
from gostwriter.enums import DashStyle, NestedListIndentMode
from tests.golden.cases import _kitchen_sink_bytes
from tests.golden.normalize import extract_parts, part_to_filename

REPO_ROOT = Path(__file__).resolve().parent.parent
SNAPSHOT_DIR = Path(__file__).resolve().parent / "golden" / "snapshots"

BASICS_OVERRIDE = Basics(
    dash=DashStyle.EN_DASH, nested_list_mode=NestedListIndentMode.STAIRCASE, size_body_pt=13.0, font_body="Arial"
)


def _edited(cfg: DocConfig) -> DocConfig:
    """Конфиг с правками пользователя: обновление стиля, новые стили, правки elements/page/header_footer."""
    cfg = cfg.copy()
    cfg.styles.update(
        "heading_1",
        run={"size_pt": 16.0, "color": None},
        para={"page_break_before": False, "tabs": [Tab("right", "@body_width", "dot"), Tab("left", 2.5)]},
    )
    cfg.styles.add(
        "quote",
        ParagraphStyleDef(
            name='Цитата "x"\t\\',
            style_id="GostQuote",
            base="normal",
            run=RunProps(italic=True),
            para=ParaProps(left_cm=2.0, first_line_cm=0.0, borders={"top": BorderLine(color="B0B0B0")}),
        ),
    )
    cfg.styles.add("mark", CharacterStyleDef(name="Метка", style_id="GostMark", run=RunProps(bold=True)))
    cfg.styles.add("tbl_extra", TableFormat(align="left"))
    cfg.styles.remove("term_bold")
    cfg.styles.doc_defaults.size_pt = 11.0
    cfg.elements.table.caption.label = "Табл."
    cfg.elements.lists.letters.forbidden = "ё"
    cfg.elements.headings.levels = ("heading_1", "heading_2")
    cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"
    cfg.page.margins.left_mm = 31.5
    cfg.word.auto_hyphenation = False
    cfg.header_footer.doc_code = None
    return cfg


def _cases() -> dict[str, DocConfig]:
    out: dict[str, DocConfig] = {}
    for name in ("gost_732_2017", "vkr"):
        out[f"{name}"] = get_preset(name)
        out[f"{name}+basics"] = get_preset(name, BASICS_OVERRIDE)
        out[f"{name}+edits"] = _edited(get_preset(name))
        out[f"{name}+basics+edits"] = _edited(get_preset(name, BASICS_OVERRIDE))
    out["gost+amendment"] = get_preset("gost_732_2017", BASICS_OVERRIDE, amendment_right_10mm=True)
    out["gost+amendment+edits"] = _edited(get_preset("gost_732_2017", amendment_right_10mm=True))
    return out


CASES = _cases()


@pytest.mark.parametrize("case", sorted(CASES))
@pytest.mark.parametrize("diff_only", [False, True])
def test_round_trip(case: str, diff_only: bool) -> None:
    cfg = CASES[case]
    text = dump_toml(cfg, diff_only=diff_only)
    loaded = load_config(text)
    assert loaded.to_dict() == cfg.to_dict()
    assert list(loaded.styles.paragraph) == list(cfg.styles.paragraph)
    # дамп детерминирован и стабилен при повторе
    assert dump_toml(loaded, diff_only=diff_only) == text


def test_dump_diff_is_small_and_full_is_complete(tmp_path: Path) -> None:
    cfg = get_preset("vkr")
    assert "[styles.heading_1.run]" in dump_toml(cfg)
    assert "[elements.table.caption]" in dump_toml(cfg)
    diff = dump_toml(cfg, diff_only=True)
    assert "[styles" not in diff and "[elements" not in diff
    assert diff.count("extends") == 1

    edited = _edited(cfg)
    diff = dump_toml(edited, diff_only=True)
    assert 'label = "Табл."' in diff and "[styles.quote]" in diff and "[styles.heading_1.run]" in diff
    assert 'type = "character"' in diff and 'type = "table"' in diff
    assert 'term_bold = "@delete"' in diff

    out = tmp_path / "dump.toml"
    text = dump_toml(edited, out)
    assert out.read_text(encoding="utf-8") == text
    assert load_config(out).to_dict() == edited.to_dict()
    assert load_config(str(out)).to_dict() == edited.to_dict()


def test_dump_escaping_and_utf8() -> None:
    text = dump_toml(_edited(get_preset("gost_732_2017")))
    assert 'name = "Цитата \\"x\\"\\t\\\\"' in text
    assert "\\u" not in text.replace("\\\\u", "")  # кириллица и тире остаются UTF-8


# ---------------------------------------------------------------------------
# Загрузка: возможности формата
# ---------------------------------------------------------------------------


def test_extends_alias_and_options() -> None:
    cfg = load_config('extends = "gost"\n[options]\namendment_right_10mm = true\n')
    assert cfg.name == "gost_732_2017"
    assert cfg.options == {"amendment_right_10mm": True}
    assert cfg.page.margins.right_mm == 10.0
    assert load_config('extends = "dik"').name == "vkr"
    assert load_config({"extends": "GOST-732-2017".lower()}).name == "gost_732_2017"


def test_basics_enum_strings() -> None:
    cfg = load_config('extends = "gost_732_2017"\n[basics]\ndash = "–"\nnested_list_mode = "staircase"\nsize_body_pt = 13\n')
    assert cfg.basics.dash is DashStyle.EN_DASH
    assert cfg.basics.nested_list_mode is NestedListIndentMode.STAIRCASE
    assert cfg.dash_char == "–"
    assert cfg.basics.size_body_pt == 13
    assert load_config('extends = "gost"\n[basics]\ndash = "en"').basics.dash is DashStyle.EN_DASH


def test_none_marker() -> None:
    cfg = load_config(
        'extends = "vkr"\n'
        '[header_footer]\ndoc_code = "@none"\n'
        '[styles.heading_1.run]\ncolor = "@none"\nsize_pt = 18\n'
        '[styles.heading_1.para]\ntabs = "@none"\n'
    )
    assert cfg.header_footer.doc_code is None
    assert cfg.styles["heading_1"].run.color is None
    assert cfg.styles["heading_1"].run.size_pt == 18
    assert cfg.styles["heading_1"].para.tabs is None


def test_tab_positions_numbers_and_anchors() -> None:
    cfg = load_config(
        'extends = "gost"\n[styles.formula.para]\n'
        'tabs = [{ kind = "center", pos = "@body_center" }, { kind = "right", pos = "@body_width" },'
        ' { kind = "left", pos = 3 }]\n'
    )
    tabs = cfg.styles["formula"].para.tabs
    assert [t.pos for t in tabs] == ["@body_center", "@body_width", 3]
    assert tabs[2].leader == "none"
    with pytest.raises(ConfigError, match=r"styles\.formula\.para\.tabs\[0\]\.pos"):
        load_config('extends = "gost"\n[styles.formula.para]\ntabs = [{ kind = "left", pos = "@nowhere" }]\n')


def test_new_paragraph_and_character_styles_usable() -> None:
    cfg = load_config(
        'extends = "gost_732_2017"\n'
        '[styles.quote]\nname = "Цитата"\nstyle_id = "GostQuote"\nbase = "normal"\n'
        "[styles.quote.run]\nitalic = true\n[styles.quote.para]\nleft_cm = 2.0\nfirst_line_cm = 0.0\n"
        '[styles.accent]\ntype = "character"\nname = "Акцент"\nstyle_id = "GostAccent"\n'
        "[styles.accent.run]\nbold = true\n"
        '[styles.grid]\ntype = "table"\nalign = "left"\n'
        '[elements.note]\nstyle = "quote"\n'
    )
    assert "quote" in cfg.styles.paragraph and "accent" in cfg.styles.character and "grid" in cfg.styles.table
    assert cfg.styles.paragraph["quote"].para.left_cm == 2.0
    assert cfg.elements.note.style == "quote"

    doc = create_document(cfg)
    p = doc.add_text("Цитата из источника", style="quote")
    assert p.style.name == "Цитата"
    assert p.style.element.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}styleId") == "GostQuote"
    assert any(s.name == "Акцент" for s in doc.raw_doc.styles)


def test_styles_update_existing_in_any_store() -> None:
    cfg = load_config(
        'extends = "vkr"\n'
        "[styles.heading_1.run]\nsize_pt = 20\n"
        "[styles.letter_spaced.run]\nspacing_twips = 40\n"
        "[styles.doc_defaults]\nsize_pt = 12\n"
    )
    assert cfg.styles["heading_1"].run.size_pt == 20
    assert cfg.styles.character["letter_spaced"].run.spacing_twips == 40
    assert cfg.styles.doc_defaults.size_pt == 12


def test_numbering_levels_replace_list() -> None:
    base = get_preset("gost_732_2017")
    first = base.numbering["list_dash"].levels[0]
    cfg = load_config(
        'extends = "gost"\n[[numbering.list_dash.levels]]\n'
        f'fmt = "bullet"\ntext = "-"\nleft_dxa = {first.left_dxa}\nfirst_line_dxa = {first.first_line_dxa}\n'
    )
    assert [lvl.text for lvl in cfg.numbering["list_dash"].levels] == ["-"]


def test_user_dict_source_not_mutated() -> None:
    data = {"extends": "gost", "basics": {"dash": "en"}, "styles": {"heading_1": {"run": {"size_pt": 17}}}}
    snapshot = repr(data)
    load_config(data)
    assert repr(data) == snapshot


# ---------------------------------------------------------------------------
# Строгая валидация
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("toml", "path"),
    [
        ('extends = "gost"\nbogus = 1\n', "bogus"),
        ('extends = "gost"\n[page]\nwidht_mm = 1\n', "page.widht_mm"),
        ('extends = "gost"\n[page.margins]\nleft = 3\n', "page.margins.left"),
        ('extends = "gost"\n[elements.table.caption]\nlable = "x"\n', "elements.table.caption.lable"),
        ('extends = "gost"\n[elements.nonexistent]\nx = 1\n', "elements.nonexistent"),
        ('extends = "gost"\n[styles.heading_1.run]\nsize = 3\n', "styles.heading_1.run.size"),
        ('extends = "gost"\n[styles.heading_1.para]\nalign = "middle"\n', "styles.heading_1.para.align"),
        ('extends = "gost"\n[styles.heading_1]\nbogus = 1\n', "styles.heading_1.bogus"),
        ('extends = "gost"\n[styles.fresh]\nstyle_id = "X"\n', "styles.fresh.name"),
        ('extends = "gost"\n[styles.fresh]\ntype = "weird"\nname = "A"\nstyle_id = "B"\n', "styles.fresh.type"),
        ('extends = "gost"\n[styles.heading_1]\ntype = "character"\n', "styles.heading_1.type"),
        ('extends = "gost"\n[styles.fresh]\nname = "A"\nstyle_id = "B"\nbase = "no_such"\n', "styles.fresh.base"),
        ('extends = "gost"\n[basics]\nfont = "x"\n', "basics.font"),
        ('extends = "gost"\n[basics]\ndash = "~"\n', "basics"),
        ('extends = "gost"\n[options]\nbogus = true\n', "options"),
        ('extends = "no_such_preset"\n', "preset"),
        ('[basics]\nsize_body_pt = 12\n', "extends"),
        ('extends = "gost"\n[elements.table]\ncaption = 5\n', "elements.table.caption"),
        ('extends = "gost"\n[elements.note]\nstyle = "no_such"\n', "elements.note.style"),
        ('extends = "gost"\n[[numbering.list_dash.levels]]\nfmt = "decimal"\ntext = "%1"\nbogus = 1\n',
         "numbering.list_dash.levels[0].bogus"),
        ('extends = "gost"\n[[numbering.list_dash.levels]]\nfmt = "decimal"\n', "numbering.list_dash.levels[0].text"),
        ('extends = "gost"\n[[numbering.list_dash.levels]]\nfmt = "roman"\ntext = "%1"\n',
         "numbering.list_dash.levels[0].fmt"),
        ('extends = "gost"\n[styles]\nno_such_style = "@delete"\n', "styles.no_such_style"),
    ],
)
def test_strict_errors_have_dotted_path(toml: str, path: str) -> None:
    with pytest.raises(ConfigError) as ei:
        load_config(toml)
    assert path in str(ei.value), str(ei.value)


def test_invalid_toml_and_missing_file(tmp_path: Path) -> None:
    with pytest.raises(ConfigError, match="TOML"):
        load_config('extends = "gost"\n[oops\n')
    with pytest.raises(ConfigError, match="не найден"):
        load_config(tmp_path / "missing.toml")


# ---------------------------------------------------------------------------
# Корневой config.toml и golden-кейс из TOML
# ---------------------------------------------------------------------------


def test_root_config_toml_loads_and_uncommented_version_loads() -> None:
    path = REPO_ROOT / "config.toml"
    cfg = load_config(path)
    cfg.validate()
    assert cfg.name == "gost_732_2017"

    text = path.read_text(encoding="utf-8")
    uncommented = re.sub(r"^# (?=\[[\w.]+\]$|\w+ = )", "", text, flags=re.M)
    assert uncommented != text
    full = load_config(uncommented)
    assert full.options == {"amendment_right_10mm": True}
    assert full.basics.dash is DashStyle.EN_DASH
    assert full.styles.paragraph["quote"].name == "Цитата"
    assert full.elements.note.style == "quote"
    assert full.elements.table.caption.label == "Табл."


GOLDEN_GOST_OVERRIDES_TOML = """
extends = "gost_732_2017"

[options]
amendment_right_10mm = true

[basics]
dash = "–"
nested_list_mode = "staircase"
"""


def test_toml_reproduces_golden_gost_overrides() -> None:
    cfg = load_config(GOLDEN_GOST_OVERRIDES_TOML)
    actual = extract_parts(_kitchen_sink_bytes(cfg))

    case_dir = SNAPSHOT_DIR / "gost_overrides"
    expected = {p.name: p.read_text(encoding="utf-8") for p in case_dir.iterdir() if p.is_file()}
    got = {part_to_filename(part): text for part, text in actual.items()}
    assert got.keys() == expected.keys()
    for fname in sorted(expected):
        assert got[fname] == expected[fname], f"{fname} differs from golden snapshot"


# ---------------------------------------------------------------------------
# Публичный API: config как Path / .toml, умолчание ГОСТ
# ---------------------------------------------------------------------------


def test_public_exports() -> None:
    assert gostwriter.load_config is load_config
    assert gostwriter.dump_toml is dump_toml


def test_api_accepts_toml_path_and_str(tmp_path: Path) -> None:
    toml = tmp_path / "my.toml"
    toml.write_text('extends = "vkr"\n[basics]\nsize_body_pt = 13\n', encoding="utf-8")

    for ref in (toml, str(toml)):
        doc = create_document(ref)
        assert doc.config.name == "vkr" and doc.config.basics.size_body_pt == 13

    dotx = tmp_path / "t.dotx"
    gostwriter.build_dotx_template(dotx, config=toml)
    assert dotx.exists()
    gdoc = gostwriter.create_template_document(toml)
    assert gdoc.config.name == "vkr"

    src = tmp_path / "src.docx"
    create_document("gost_732_2017").save_docx(src)
    opened = gostwriter.open_document(src, config=toml)
    assert opened.config.name == "vkr"
    converted = gostwriter.open_document(src)
    report = converted.convert_to_preset(toml)
    assert report is not None and converted.config.name == "vkr"


def test_default_preset_is_gost_everywhere(tmp_path: Path) -> None:
    import docx

    from gostwriter.authoring._context import unwrap_doc

    assert create_document().config.name == "gost_732_2017"
    assert create_document(None).config.name == "gost_732_2017"
    assert gostwriter.GostDocument().config.name == "gost_732_2017"
    assert gostwriter.create_template_document().config.name == "gost_732_2017"
    src = tmp_path / "s.docx"
    create_document("vkr").save_docx(src)
    assert gostwriter.open_document(src).config.name == "gost_732_2017"
    assert unwrap_doc(docx.Document())[1].name == "gost_732_2017"
    assert create_document("vkr").config.name == "vkr"


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def _run_cli(*args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["PYTHONPATH"] = os.pathsep.join([str(REPO_ROOT / "src"), env.get("PYTHONPATH", "")])
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        [sys.executable, "-m", "gostwriter.config", *args],
        capture_output=True,
        env=env,
        cwd=tempfile.gettempdir(),
    )


def test_cli_dump_preset_and_file(tmp_path: Path) -> None:
    res = _run_cli("dump", "gost_732_2017")
    assert res.returncode == 0, res.stderr
    text = res.stdout.decode("utf-8")
    assert text == dump_toml(get_preset("gost_732_2017"))

    res = _run_cli("dump", "vkr", "--diff")
    assert res.returncode == 0
    assert 'extends = "vkr"' in res.stdout.decode("utf-8") and "[styles" not in res.stdout.decode("utf-8")

    src = tmp_path / "src.toml"
    src.write_text('extends = "gost"\n[basics]\ndash = "–"\n[elements.table.caption]\nlabel = "Табл."\n', encoding="utf-8")
    out = tmp_path / "out.toml"
    res = _run_cli("dump", str(src), "--diff", "-o", str(out))
    assert res.returncode == 0, res.stderr
    assert load_config(out).to_dict() == load_config(src).to_dict()
    assert 'label = "Табл."' in out.read_text(encoding="utf-8")


def test_cli_validate(tmp_path: Path) -> None:
    good = tmp_path / "good.toml"
    good.write_text('extends = "gost"\n', encoding="utf-8")
    res = _run_cli("validate", str(good))
    assert res.returncode == 0 and b"OK" in res.stdout

    bad = tmp_path / "bad.toml"
    bad.write_text('extends = "gost"\n[elements.table.caption]\nlable = "x"\n', encoding="utf-8")
    res = _run_cli("validate", str(bad))
    assert res.returncode != 0
    assert "elements.table.caption.lable" in res.stderr.decode("utf-8")

    res = _run_cli("validate", str(REPO_ROOT / "config.toml"))
    assert res.returncode == 0, res.stderr
