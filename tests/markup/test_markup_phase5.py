"""GWML, фаза 5: фронтматтер +++, <include>, gostwriter.render() и CLI gostwriter build/check."""

from __future__ import annotations

import base64
import os
import subprocess
import sys
import textwrap
from pathlib import Path

import docx
import pytest

import gostwriter
from gostwriter import MarkupError, render
from gostwriter.markup.cli import main
from gostwriter.markup.frontmatter import has_frontmatter, split_frontmatter

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)


def _write(path: Path, text: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(textwrap.dedent(text).lstrip("\n"), encoding="utf-8")
    return path


# --- frontmatter -------------------------------------------------------------------------------------


def test_split_frontmatter_and_line_offset():
    raw = (
        "+++\n"
        'extends = "gost_732_2017"\n'
        "[elements.markup]\n"
        'numbering = "by_section"\n'
        "+++\n"
        "\n"
        "# Раздел\n"
    )
    assert has_frontmatter(raw)
    cfg, body, first_line = split_frontmatter(raw, source="r.gw")
    assert cfg is not None and cfg.elements.markup.numbering == "by_section"
    assert body == "\n# Раздел\n"
    assert first_line == 6


def test_frontmatter_errors():
    with pytest.raises(MarkupError, match="не закрыт"):
        split_frontmatter('+++\nextends = "gost_732_2017"\n', source="r.gw")
    with pytest.raises(MarkupError, match="ошибка TOML") as ei:
        split_frontmatter("+++\nextends = [unclosed\n+++\n", source="r.gw")
    assert ei.value.source == "r.gw" and ei.value.line >= 2
    with pytest.raises(MarkupError, match="ошибка конфигурации"):
        split_frontmatter('+++\nunknown_key = 1\n+++\n', source="r.gw")


# --- render() & <include> ----------------------------------------------------------------------------


def test_top_level_exports():
    assert hasattr(gostwriter, "render") and hasattr(gostwriter, "MarkupError")
    assert gostwriter.render is render and gostwriter.MarkupError is MarkupError


def test_render_gw_with_frontmatter_recursive_includes_and_relative_image(tmp_path: Path):
    img = tmp_path / "assets" / "chart.png"
    img.parent.mkdir(parents=True)
    img.write_bytes(PNG)

    _write(
        tmp_path / "chapters" / "sub" / "detail.gw",
        """
        Детали в таблице <ref tab:det/>.

        <table id=tab:det title="Детали" widths="80 80">
        Параметр | Значение
        ===
        Скорость | 100
        </table>
        """,
    )
    _write(
        tmp_path / "chapters" / "01_intro.gw",
        """
        # Основная часть

        См. рисунок <ref fig:c/> и таблицу <ref tab:det/>.

        <figure id=fig:c src="assets/chart.png" width=80>Диаграмма из подкаталога</figure>

        <include sub/detail.gw/>
        """,
    )
    src = _write(
        tmp_path / "report.gw",
        """
        +++
        extends = "gost_732_2017"

        [styles.note_small]
        name = "Мелкий"
        style_id = "GostSmall"
        base = "normal"
        run = { size_pt = 12 }

        [elements.markup]
        numbering = "by_section"
        +++

        <toc/>

        # ВВЕДЕНИЕ {unnumbered}

        <p style=note_small>Вводный абзац.</p>

        <include src="chapters/01_intro.gw"/>
        """,
    )
    out = tmp_path / "out.docx"
    saved = render(src, out)
    assert saved == out and out.is_file()

    d = docx.Document(str(out))
    texts = [p.text for p in d.paragraphs]
    assert "Вводный абзац." in texts
    assert "См. рисунок 1.1 и таблицу 1.1." in texts
    assert "Рисунок 1.1 — Диаграмма из подкаталога" in texts
    assert "Таблица 1.1 — Детали" in texts


def test_render_without_frontmatter_and_config_conflict(tmp_path: Path):
    src = _write(tmp_path / "plain.gw", "# Раздел\n\nТекст -- тире.\n")
    out = tmp_path / "plain.docx"
    assert render(src, out) == out
    assert out.is_file()

    out_vkr = tmp_path / "vkr.docx"
    assert render(src, out_vkr, config="vkr") == out_vkr
    assert out_vkr.is_file()

    with_fm = _write(tmp_path / "fm.gw", '+++\nextends = "gost_732_2017"\n+++\n\n# А\n')
    with pytest.raises(MarkupError, match="и во фронтматтере"):
        render(with_fm, tmp_path / "fail.docx", config="vkr")


def test_include_errors_report_included_file_and_line_and_cycles(tmp_path: Path):
    # Ошибка синтаксиса во включённом файле указывает на этот файл и строку
    _write(tmp_path / "ch.gw", "Строка 1\n\n<tabel/>\n")
    root = _write(tmp_path / "root.gw", "# Начало\n\n<include ch.gw/>\n")
    with pytest.raises(MarkupError, match="неизвестный тег <tabel>") as ei:
        render(root, tmp_path / "out.docx")
    assert "ch.gw" in ei.value.source and ei.value.line == 3

    # Ошибка ссылки во включённом файле также указывает на него
    _write(tmp_path / "bad_ref.gw", "Текст\nсм. <ref nope/>.\n")
    root_ref = _write(tmp_path / "root_ref.gw", "<include bad_ref.gw/>\n")
    with pytest.raises(MarkupError, match="неизвестный id «nope»") as ei2:
        render(root_ref, tmp_path / "out.docx")
    assert "bad_ref.gw" in ei2.value.source and (ei2.value.line, ei2.value.col) == (2, 5)

    # Фронтматтер во включаемом файле запрещён
    _write(tmp_path / "inc_fm.gw", '+++\nextends = "gost_732_2017"\n+++\nТекст\n')
    root_fm = _write(tmp_path / "root_fm.gw", '<include src="inc_fm.gw"/>\n')
    with pytest.raises(MarkupError, match="запрещён во включаемом файле") as ei3:
        render(root_fm, tmp_path / "out.docx")
    assert "inc_fm.gw" in ei3.value.source

    # Цикл: a.gw -> b.gw -> a.gw
    _write(tmp_path / "a.gw", "<include b.gw/>\n")
    _write(tmp_path / "b.gw", "<include a.gw/>\n")
    with pytest.raises(MarkupError, match="циклическое включение"):
        render(tmp_path / "a.gw", tmp_path / "cyc.docx")

    # Самоподключение
    self_inc = _write(tmp_path / "self.gw", "<include self.gw/>\n")
    with pytest.raises(MarkupError, match="циклическое включение"):
        render(self_inc, tmp_path / "self.docx")

    # Конфликт позиционного и src= и пустой <include/>
    both = _write(tmp_path / "both.gw", '<include a.gw src="b.gw"/>\n')
    with pytest.raises(MarkupError, match="укажите что-то одно"):
        render(both, tmp_path / "both.docx")
    empty = _write(tmp_path / "empty.gw", "<include/>\n")
    with pytest.raises(MarkupError, match="укажите путь"):
        render(empty, tmp_path / "empty.docx")


# --- CLI gostwriter build / check --------------------------------------------------------------------


def test_cli_build_and_check_success_and_default_out(tmp_path: Path, capsys):
    src = _write(
        tmp_path / "report.gw",
        """
        # Раздел

        Текст с <ref t1/>.

        <table id=t1 widths="* 40">
        Колонка | Значение
        ===
        X | 1
        </table>
        """,
    )
    assert main(["check", str(src)]) == 0
    assert not (tmp_path / "report.docx").exists()
    out_text = capsys.readouterr().out
    assert "OK:" in out_text

    assert main(["build", str(src)]) == 0
    assert (tmp_path / "report.docx").is_file()

    custom = tmp_path / "nested" / "custom.docx"
    custom.parent.mkdir()
    assert main(["build", str(src), "-o", str(custom)]) == 0
    assert custom.is_file()


def test_cli_build_pdf_calls_word_exporter(tmp_path: Path, monkeypatch):
    calls: list[tuple[Path, Path]] = []

    def fake_pdf(docx_path, pdf_path=None):
        calls.append((Path(docx_path), Path(pdf_path)))
        return "OK"

    monkeypatch.setattr("gostwriter.markup.cli.update_and_export_pdf", fake_pdf)
    src = _write(tmp_path / "doc.gw", "# Заголовок\n\nТекст.\n")
    out = tmp_path / "res.docx"
    assert main(["build", str(src), "-o", str(out), "--pdf"]) == 0
    assert calls == [(out, tmp_path / "res.pdf")]


@pytest.mark.parametrize(
    "content,expected",
    [
        ("+++\nextends = 'gost_732_2017'\n+++\n\n\n<tabel/>\n", "неизвестный тег <tabel>"),
        ("См. <ref none/>.\n", "неизвестный id"),
        ('<table widths="100 100">\nA | B\n===\n1 | 2\n</table>\n', "больше ширины полосы"),
        ("########## Десятый уровень\n", "не может быть больше 9"),
    ],
)
def test_cli_check_errors_return_one_without_traceback(tmp_path: Path, capsys, content: str, expected: str):
    src = _write(tmp_path / "bad.gw", content)
    rc = main(["check", str(src)])
    captured = capsys.readouterr()
    assert rc == 1
    assert expected in captured.err
    assert "Traceback" not in captured.err
    assert len(captured.err.strip().splitlines()) == 1


def test_cli_missing_file_returns_one(tmp_path: Path, capsys):
    rc = main(["build", str(tmp_path / "missing.gw")])
    captured = capsys.readouterr()
    assert rc == 1
    assert "missing.gw" in captured.err
    assert "Traceback" not in captured.err


def test_cli_module_entry_point_check(tmp_path: Path):
    src = _write(tmp_path / "ok.gw", "# Заголовок\n\nТекст.\n")
    env = dict(os.environ)
    src_root = str(Path(__file__).resolve().parents[2] / "src")
    env["PYTHONPATH"] = os.pathsep.join([src_root, env.get("PYTHONPATH", "")])
    env["PYTHONIOENCODING"] = "utf-8"
    res = subprocess.run(
        [sys.executable, "-m", "gostwriter.markup", "check", str(src)],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )
    assert res.returncode == 0
    assert "OK:" in res.stdout
