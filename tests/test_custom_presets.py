"""Тесты пользовательских глобальных пресетов, шапки PRESET, изоляции ошибок и CLI управления пресетами."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

from gostwriter import (
    Basics,
    ConfigError,
    PresetInfo,
    available_presets,
    build_dotx_template,
    convert_to_preset,
    create_document,
    dump_toml,
    get_preset,
    get_preset_info,
    list_presets,
    load_config,
    open_document,
    refresh_presets,
    register_preset,
    render,
    user_presets_dir,
)
from gostwriter.config.presets import (
    ENV_USER_PRESETS_DIR,
    _REGISTRY,
    install_preset_file,
    remove_preset_file,
    scaffold_preset_file,
    validate_preset_file,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def isolated_presets_dir(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    pdir = tmp_path / "user_presets"
    monkeypatch.setenv(ENV_USER_PRESETS_DIR, str(pdir))
    refresh_presets()
    yield pdir
    refresh_presets()


def _run_cli(presets_dir: Path, *args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["PYTHONPATH"] = os.pathsep.join([str(REPO_ROOT / "src"), env.get("PYTHONPATH", "")])
    env["PYTHONIOENCODING"] = "utf-8"
    env[ENV_USER_PRESETS_DIR] = str(presets_dir)
    return subprocess.run(
        [sys.executable, "-m", "gostwriter.config", *args],
        capture_output=True,
        env=env,
        cwd=str(presets_dir.parent),
    )


_VALID_PRESET_SRC = '''"""Тестовый пресет вуза."""
from gostwriter import Basics, DocConfig, presets

PRESET = {
    "name": "bmstu_vkr",
    "title": "ВКР МГТУ им. Н.Э. Баумана",
    "description": "Пояснительная записка по СТО МГТУ: левое поле 25 мм, Заголовок 1 по центру ПРОПИСНЫМИ.",
    "when_to_use": "Когда пользователь упоминает МГТУ, Бауманку или СТО МГТУ.",
    "aliases": ["bmstu", "baumanka"],
    "base": "gost_732_2017",
    "options": {"wide_right": "bool — правое поле 10 мм вместо 15 мм"},
}

def build(basics: Basics | None = None, *, wide_right: bool = False) -> DocConfig:
    cfg = presets.gost_732_2017(basics, amendment_right_10mm=wide_right)
    cfg.page.margins.left_mm = 25.0
    cfg.styles.update("heading_1", run={"all_caps": True, "size_pt": 15.0}, para={"align": "center", "first_line_cm": 0.0})
    cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"
    return cfg
'''


def test_builtin_preset_metadata(isolated_presets_dir: Path) -> None:
    assert user_presets_dir() == isolated_presets_dir
    infos = list_presets()
    names = [i.name for i in infos]
    assert names[:2] == ["gost_732_2017", "vkr"]
    assert all(isinstance(i, PresetInfo) for i in infos)

    gost_info = get_preset_info("gost")
    assert gost_info.name == "gost_732_2017"
    assert gost_info.source == "builtin"
    assert "amendment_right_10mm" in gost_info.options
    assert "gost" in gost_info.aliases

    vkr_info = get_preset_info("dik")
    assert vkr_info.name == "vkr"
    assert vkr_info.source == "builtin"
    assert "vkr_dik_2018" in vkr_info.aliases


def test_user_preset_discovery_lifecycle_and_string_usage(isolated_presets_dir: Path, tmp_path: Path) -> None:
    isolated_presets_dir.mkdir(parents=True, exist_ok=True)
    # Служебный файл с '_' должен игнорироваться
    (isolated_presets_dir / "_shared_helper.py").write_text("VALUE = 1\n", encoding="utf-8")
    (isolated_presets_dir / "bmstu_vkr.py").write_text(_VALID_PRESET_SRC, encoding="utf-8")

    assert "bmstu_vkr" in available_presets()
    info = get_preset_info("bmstu")  # поиск по алиасу
    assert info.name == "bmstu_vkr"
    assert info.source == "user"
    assert info.title == "ВКР МГТУ им. Н.Э. Баумана"
    assert "bmstu" in info.aliases

    # get_preset проставляет name, options и автоматически вызывает finalize()
    cfg = get_preset("bmstu_vkr", wide_right=True)
    assert cfg.name == "bmstu_vkr"
    assert cfg.options == {"wide_right": True}
    assert cfg.page.margins.left_mm == 25.0
    assert cfg.page.margins.right_mm == 10.0
    assert cfg.styles.paragraph["builtin_heading_1"].run.all_caps is True
    assert cfg.styles.paragraph["builtin_heading_1"].para.align == "center"
    assert cfg.numbering["headings"].levels[0].align == "center"
    assert cfg.numbering["headings"].levels[0].first_line_dxa == 0

    # with_basics работает поверх пользовательского пресета и сохраняет его опции/правки
    cfg_arial = cfg.with_basics(font_body="Arial", dash="en")
    assert cfg_arial.name == "bmstu_vkr"
    assert cfg_arial.page.margins.left_mm == 25.0
    assert cfg_arial.page.margins.right_mm == 10.0
    assert cfg_arial.styles["heading_1"].run.font == "Arial"
    assert cfg_arial.styles["heading_1"].run.size_pt == 15.0
    assert cfg_arial.dash_char == "–"

    # TOML v2 extends + dump_toml roundtrip
    toml_cfg = load_config('extends = "bmstu_vkr"\n[options]\nwide_right = true\n[basics]\ndash = "en"\n')
    assert toml_cfg.name == "bmstu_vkr"
    assert toml_cfg.page.margins.right_mm == 10.0
    assert toml_cfg.dash_char == "–"
    dumped = dump_toml(toml_cfg, diff_only=True)
    assert 'extends = "bmstu_vkr"' in dumped
    assert load_config(dumped).to_dict() == toml_cfg.to_dict()

    # Использование строкой во всех точках входа без StandardPreset
    doc = create_document("bmstu_vkr")
    assert doc.config.name == "bmstu_vkr"
    doc.add_heading("Введение", level=1)
    docx_out = doc.save(tmp_path / "bmstu.docx")

    dotx_out = build_dotx_template(tmp_path / "bmstu.dotx", "bmstu")
    assert dotx_out.is_file()

    opened = open_document(docx_out, "bmstu_vkr")
    assert opened.config.name == "bmstu_vkr"
    rep = convert_to_preset(opened, "bmstu_vkr")
    assert rep.preset == "bmstu_vkr"

    gw_file = tmp_path / "doc.gw"
    gw_file.write_text('+++\nextends = "bmstu_vkr"\n+++\n\n# Раздел\n\nТекст.\n', encoding="utf-8")
    rendered = render(gw_file, tmp_path / "gw_out.docx")
    assert rendered.is_file()


def test_broken_preset_isolation_and_builtin_protection(isolated_presets_dir: Path) -> None:
    isolated_presets_dir.mkdir(parents=True, exist_ok=True)
    (isolated_presets_dir / "broken_syntax.py").write_text("def oops(:\n", encoding="utf-8")
    (isolated_presets_dir / "no_meta.py").write_text("def build(basics=None):\n    pass\n", encoding="utf-8")
    (isolated_presets_dir / "hijack.py").write_text(
        'from gostwriter import presets\n'
        'PRESET = {"name": "vkr", "title": "X", "description": "Y"}\n'
        'def build(basics=None): return presets.gost_732_2017(basics)\n',
        encoding="utf-8",
    )

    # Основные функции не падают
    names = available_presets()
    assert names == ["gost_732_2017", "vkr"]

    all_items = list_presets(include_broken=True)
    broken = {i.name: i for i in all_items if i.error}
    assert {"broken_syntax", "no_meta", "hijack"} <= set(broken)
    assert "конфликтует со встроенным пресетом" in broken["hijack"].error

    # Явный вызов битого пресета даёт понятную ConfigError
    with pytest.raises(ConfigError, match="broken_syntax"):
        get_preset("broken_syntax")

    # Встроенный "vkr" не перехвачен
    assert get_preset("vkr").name == "vkr"

    # Битый пресет можно удалить
    removed = remove_preset_file("broken_syntax")
    assert removed.name == "broken_syntax"
    assert not (isolated_presets_dir / "broken_syntax.py").exists()

    with pytest.raises(ConfigError, match="нельзя удалить встроенный"):
        remove_preset_file("vkr")


def test_duplicate_user_aliases_and_validation_helpers(isolated_presets_dir: Path, tmp_path: Path) -> None:
    src_a = tmp_path / "a.py"
    src_a.write_text(_VALID_PRESET_SRC, encoding="utf-8")

    info, warnings = install_preset_file(src_a)
    assert info.name == "bmstu_vkr"
    assert info.path == isolated_presets_dir / "bmstu_vkr.py"
    assert warnings == []

    # Повторная установка без force запрещена, а validate того же установленного файла разрешён
    with pytest.raises(ConfigError, match="--force"):
        install_preset_file(src_a, force=False)
    same_info, _ = validate_preset_file(info.path)
    assert same_info.name == "bmstu_vkr"

    # Файл без when_to_use и с игнорированием basics выдаёт предупреждения, но валиден
    src_warn = tmp_path / "warn_uni.py"
    src_warn.write_text(
        'from gostwriter import presets\n'
        'PRESET = {"name": "warn_uni", "title": "W", "description": "Desc"}\n'
        'def build(basics=None):\n    return presets.gost_732_2017()\n',
        encoding="utf-8",
    )
    winfo, wlist = validate_preset_file(src_warn)
    assert winfo.name == "warn_uni"
    assert any("when_to_use" in w for w in wlist)
    assert any("Basics" in w for w in wlist)

    # Пересечение алиаса с уже установленным пресетом запрещено
    src_dup = tmp_path / "other.py"
    src_dup.write_text(
        'from gostwriter import presets\n'
        'PRESET = {"name": "other_uni", "title": "O", "description": "D", "aliases": ["bmstu"]}\n'
        'def build(basics=None): return presets.gost_732_2017(basics)\n',
        encoding="utf-8",
    )
    with pytest.raises(ConfigError, match="bmstu"):
        install_preset_file(src_dup)


def test_register_preset_with_info_and_cleanup(isolated_presets_dir: Path) -> None:
    register_preset(
        "rt_uni",
        lambda basics=None: get_preset("gost_732_2017", basics),
        info={"title": "Runtime Uni", "description": "Временный пресет", "when_to_use": "Для тестов"},
    )
    try:
        info = get_preset_info("rt_uni")
        assert info.source == "runtime"
        assert info.title == "Runtime Uni"
        assert "rt_uni" in available_presets()
    finally:
        _REGISTRY.pop("rt_uni", None)
    with pytest.raises(ConfigError):
        get_preset("rt_uni")


def test_cli_preset_workflow(isolated_presets_dir: Path, tmp_path: Path) -> None:
    draft = tmp_path / "draft_uni.py"

    # init
    res = _run_cli(isolated_presets_dir, "preset", "init", str(draft), "--name", "mirea_vkr", "--base", "vkr")
    assert res.returncode == 0, res.stderr.decode("utf-8")
    assert draft.is_file()

    # validate
    res = _run_cli(isolated_presets_dir, "preset", "validate", str(draft))
    assert res.returncode == 0, res.stderr.decode("utf-8")
    assert "OK: mirea_vkr" in res.stdout.decode("utf-8")

    # add
    res = _run_cli(isolated_presets_dir, "preset", "add", str(draft))
    assert res.returncode == 0, res.stderr.decode("utf-8")
    assert (isolated_presets_dir / "mirea_vkr.py").is_file()

    # add again without --force fails, with --force succeeds
    res = _run_cli(isolated_presets_dir, "preset", "add", str(draft))
    assert res.returncode != 0
    res = _run_cli(isolated_presets_dir, "preset", "add", str(draft), "--force")
    assert res.returncode == 0, res.stderr.decode("utf-8")

    # presets --json
    res = _run_cli(isolated_presets_dir, "presets", "--json")
    assert res.returncode == 0, res.stderr.decode("utf-8")
    data = json.loads(res.stdout.decode("utf-8"))
    assert Path(data["presets_dir"]) == isolated_presets_dir
    by_name = {p["name"]: p for p in data["presets"]}
    assert {"gost_732_2017", "vkr", "mirea_vkr"} <= set(by_name)
    assert by_name["mirea_vkr"]["source"] == "user"
    assert by_name["mirea_vkr"]["base"] == "vkr"

    # show --json
    res = _run_cli(isolated_presets_dir, "preset", "show", "mirea_vkr", "--json")
    assert res.returncode == 0
    assert json.loads(res.stdout.decode("utf-8"))["name"] == "mirea_vkr"

    # dump custom preset
    res = _run_cli(isolated_presets_dir, "dump", "mirea_vkr")
    assert res.returncode == 0, res.stderr.decode("utf-8")
    assert 'extends = "mirea_vkr"' in res.stdout.decode("utf-8")

    # remove
    res = _run_cli(isolated_presets_dir, "preset", "remove", "mirea_vkr")
    assert res.returncode == 0, res.stderr.decode("utf-8")
    assert not (isolated_presets_dir / "mirea_vkr.py").exists()

    # remove built-in refused
    res = _run_cli(isolated_presets_dir, "preset", "remove", "gost_732_2017")
    assert res.returncode != 0


def test_cli_text_output_and_all_broken(isolated_presets_dir: Path, tmp_path: Path) -> None:
    isolated_presets_dir.mkdir(parents=True, exist_ok=True)
    (isolated_presets_dir / "bad_one.py").write_text("PRESET = 123\n", encoding="utf-8")

    # text presets --all shows broken preset error card
    res = _run_cli(isolated_presets_dir, "presets", "--all")
    assert res.returncode == 0
    txt = res.stdout.decode("utf-8")
    assert "gost_732_2017 [builtin]" in txt
    assert "bad_one [user, ОШИБКА]" in txt

    # text preset show on broken preset
    res = _run_cli(isolated_presets_dir, "preset", "show", "bad_one")
    assert res.returncode == 0
    assert "Ошибка:" in res.stdout.decode("utf-8")

    # validate rejects non-.py and bad return type
    txt_file = tmp_path / "not_py.txt"
    txt_file.write_text("x", encoding="utf-8")
    with pytest.raises(ConfigError, match=r"\.py"):
        validate_preset_file(txt_file)

    bad_ret = tmp_path / "bad_ret.py"
    bad_ret.write_text(
        'PRESET = {"name": "bad_ret", "title": "B", "description": "D"}\n'
        'def build(basics=None):\n    return "not a DocConfig"\n',
        encoding="utf-8",
    )
    with pytest.raises(ConfigError, match="DocConfig"):
        validate_preset_file(bad_ret)


def test_defaults_have_no_instructions_or_templates(isolated_presets_dir: Path) -> None:
    for name in ("gost_732_2017", "vkr"):
        info = get_preset_info(name)
        assert info.instructions == ()
        assert info.inherit_instructions is False
        assert info.templates == {}


def test_instructions_templates_and_custom_preset_inheritance(isolated_presets_dir: Path, tmp_path: Path) -> None:
    isolated_presets_dir.mkdir(parents=True, exist_ok=True)

    # Родительский пресет z_parent (имя начинается на 'z', чтобы проверить независимость от алфавита)
    (isolated_presets_dir / "z_parent.py").write_text(
        '''from gostwriter import Basics, DocConfig, presets

PRESET = {
    "name": "z_parent",
    "title": "Базовый пресет кафедры",
    "description": "Поля 25/20/30/15, титульный лист кафедры.",
    "when_to_use": "Для отчётов кафедры.",
    "base": "gost_732_2017",
    "instructions": [
        "Не пиши приложения (<appendix>): весь код размещай в тексте раздела.",
        "Используй шаблон title_page, подставив тему и ФИО автора.",
    ],
    "templates": {
        "title_page": """
            doc.add_text("{{TOPIC}}", style="no_indent", align="center", first_line_cm=0.0)
            doc.raw_doc.add_page_break()
        """,
    },
}

def build(basics: Basics | None = None) -> DocConfig:
    cfg = presets.gost_732_2017(basics)
    cfg.page.margins.top_mm = 25.0
    return cfg
''',
        encoding="utf-8",
    )

    # Дочерний пресет a_child (идёт РАНЬШЕ z_parent по алфавиту): наследует оформление и инструкции
    (isolated_presets_dir / "a_child.py").write_text(
        '''from gostwriter import Basics, DocConfig, get_preset

PRESET = {
    "name": "a_child",
    "title": "Лабораторная работа кафедры",
    "description": "Наследует z_parent, правое поле 10 мм и без оглавления.",
    "when_to_use": "Для лабораторных работ кафедры.",
    "base": "z_parent",
    "inherit_instructions": True,
    "instructions": "Не добавляй оглавление (add_toc).",
}

def build(basics: Basics | None = None) -> DocConfig:
    cfg = get_preset("z_parent", basics)
    cfg.page.margins.right_mm = 10.0
    return cfg
''',
        encoding="utf-8",
    )

    # Второй дочерний пресет b_override: наследует оформление z_parent, но полностью заменяет инструкции
    (isolated_presets_dir / "b_override.py").write_text(
        '''from gostwriter import Basics, DocConfig, get_preset

PRESET = {
    "name": "b_override",
    "title": "Курсовая кафедры",
    "description": "Наследует оформление z_parent, но свои правила структуры.",
    "when_to_use": "Для курсовых работ кафедры.",
    "base": "z_parent",
    "inherit_instructions": False,
    "instructions": ["Обязательно добавь Приложение А с исходным кодом."],
}

def build(basics: Basics | None = None) -> DocConfig:
    return get_preset("z_parent", basics)
''',
        encoding="utf-8",
    )

    # 1. Наследование оформления + with_basics
    child_cfg = get_preset("a_child")
    assert child_cfg.name == "a_child"
    assert child_cfg.page.margins.top_mm == 25.0
    assert child_cfg.page.margins.right_mm == 10.0
    child_arial = child_cfg.with_basics(font_body="Arial")
    assert child_arial.page.margins.top_mm == 25.0
    assert child_arial.page.margins.right_mm == 10.0
    assert child_arial.styles["normal"].run.font == "Arial"

    # 2. Инструкции и шаблоны
    p_info = get_preset_info("z_parent")
    assert len(p_info.instructions) == 2
    assert "title_page" in p_info.templates
    assert "{{TOPIC}}" in p_info.templates["title_page"]

    c_info = get_preset_info("a_child")
    assert c_info.inherit_instructions is True
    assert c_info.instructions == (
        "Не пиши приложения (<appendix>): весь код размещай в тексте раздела.",
        "Используй шаблон title_page, подставив тему и ФИО автора.",
        "Не добавляй оглавление (add_toc).",
    )
    assert c_info.templates == {}

    o_info = get_preset_info("b_override")
    assert o_info.inherit_instructions is False
    assert o_info.instructions == ("Обязательно добавь Приложение А с исходным кодом.",)

    # 3. CLI presets --json и preset show отдают instructions и templates
    res = _run_cli(isolated_presets_dir, "presets", "--json")
    assert res.returncode == 0, res.stderr.decode("utf-8")
    by_name = {p["name"]: p for p in json.loads(res.stdout.decode("utf-8"))["presets"]}
    assert by_name["a_child"]["instructions"] == list(c_info.instructions)
    assert "title_page" in by_name["z_parent"]["templates"]

    res = _run_cli(isolated_presets_dir, "preset", "show", "z_parent")
    assert res.returncode == 0
    show_txt = res.stdout.decode("utf-8")
    assert "Инструкции для агента:" in show_txt
    assert "--- Шаблон [title_page] ---" in show_txt

    # 4. Валидация нового дочернего пресета через файл до установки
    draft_child = tmp_path / "draft_child.py"
    draft_child.write_text(
        'from gostwriter import get_preset\n'
        'PRESET = {"name": "c_child", "title": "C", "description": "D", "base": "a_child", '
        '"inherit_instructions": True, "instructions": ["Правило C"]}\n'
        'def build(basics=None): return get_preset("a_child", basics)\n',
        encoding="utf-8",
    )
    c_val, _ = validate_preset_file(draft_child)
    assert len(c_val.instructions) == 4 and c_val.instructions[-1] == "Правило C"


def test_preset_inheritance_cycles_and_invalid_meta(isolated_presets_dir: Path, tmp_path: Path) -> None:
    isolated_presets_dir.mkdir(parents=True, exist_ok=True)
    # Цикл наследования инструкций
    (isolated_presets_dir / "cyc_a.py").write_text(
        'from gostwriter import presets\n'
        'PRESET = {"name": "cyc_a", "title": "A", "description": "A", "base": "cyc_b", "inherit_instructions": True}\n'
        'def build(basics=None): return presets.gost_732_2017(basics)\n',
        encoding="utf-8",
    )
    (isolated_presets_dir / "cyc_b.py").write_text(
        'from gostwriter import presets\n'
        'PRESET = {"name": "cyc_b", "title": "B", "description": "B", "base": "cyc_a", "inherit_instructions": True}\n'
        'def build(basics=None): return presets.gost_732_2017(basics)\n',
        encoding="utf-8",
    )
    # Цикл вызова build()
    (isolated_presets_dir / "build_a.py").write_text(
        'from gostwriter import get_preset\n'
        'PRESET = {"name": "build_a", "title": "BA", "description": "BA"}\n'
        'def build(basics=None): return get_preset("build_b", basics)\n',
        encoding="utf-8",
    )
    (isolated_presets_dir / "build_b.py").write_text(
        'from gostwriter import get_preset\n'
        'PRESET = {"name": "build_b", "title": "BB", "description": "BB"}\n'
        'def build(basics=None): return get_preset("build_a", basics)\n',
        encoding="utf-8",
    )

    broken = {i.name: i for i in list_presets(include_broken=True) if i.error}
    assert "цикл наследования инструкций" in broken["cyc_a"].error
    assert "цикл наследования инструкций" in broken["cyc_b"].error

    with pytest.raises(ConfigError, match="цикл вызова пресетов"):
        get_preset("build_a")

    bad_tmpl = tmp_path / "bad_tmpl.py"
    bad_tmpl.write_text(
        'from gostwriter import presets\n'
        'PRESET = {"name": "bad_tmpl", "title": "T", "description": "D", "templates": {"title_page": 123}}\n'
        'def build(basics=None): return presets.gost_732_2017(basics)\n',
        encoding="utf-8",
    )
    with pytest.raises(ConfigError, match=r"PRESET\.templates\.title_page"):
        validate_preset_file(bad_tmpl)
