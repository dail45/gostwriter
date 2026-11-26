"""GWML, фаза 4: <formula>+<where>, <appendix>, <callout>, <call>, НИР-теги и t-string (3.14+)."""

from __future__ import annotations

import base64
import sys
from pathlib import Path

import pytest

from gostwriter import (
    ExecutorEntry,
    ExecutorGroup,
    NirAbstractData,
    NirTitlePageData,
    Span,
    add_executors_list,
    add_nir_abbreviations,
    add_nir_abstract,
    add_nir_terms,
    add_nir_title_page,
    create_document,
    omml_frac,
    omml_run,
    omml_sub,
    presets,
)
from gostwriter.enums import AppendixStatus
from gostwriter.markup import MarkupError, parse
from gostwriter.markup.ast import Appendix, Call, Callout, Formula, Nir
from tests.golden.normalize import extract_parts

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)


def new_doc(*, numbering: str = "continuous"):
    cfg = presets.gost_732_2017()
    cfg.elements.markup.numbering = numbering
    return create_document(cfg)


def parts(doc, tmp_path: Path, name: str) -> dict[str, str]:
    out = tmp_path / f"{name}.docx"
    doc.save(out)
    return extract_parts(out.read_bytes())


def paragraphs(doc) -> list[str]:
    return [p.text for p in doc.raw_doc.paragraphs]


# --- <formula> + <where> ----------------------------------------------------------------------------


def test_formula_and_where_xml_equivalence(tmp_path):
    v_expr = omml_run("v") + omml_run("=", style_italic=False) + omml_frac(omml_run("s"), omml_run("t"))
    e_expr = omml_run("E") + omml_run("=", style_italic=False) + omml_sub(omml_run("m"), omml_run("0"))

    manual = new_doc()
    manual.add_heading("Кинематика", level=1)
    manual.add_text("Скорость вычисляется по формуле (1), энергия — по формуле (2).")
    manual.add_formula(
        v_expr,
        number_str="1",
        explication=[
            (Span("v", italic=True), "скорость, м/с"),
            ([Span("m", italic=True), Span("0", sub=True)], "начальная масса | кг."),
        ],
    )
    manual.add_formula(e_expr, number_str="2", punct=".")
    manual.add_formula(e_expr)

    marked = new_doc()
    marked.write(
        r"""
        # Кинематика

        Скорость вычисляется по формуле (<ref eq:speed/>), энергия -- по формуле (<ref eq:e/>).

        <formula id=eq:speed omml=@v/>
        <where>
        *v*            | скорость, м/с
        *m*<sub>0</sub> | начальная масса \| кг.
        </where>

        <formula id=eq:e omml=@e punct="."/>

        <formula n=none omml=@e/>
        """,
        v=v_expr,
        e=e_expr,
    )
    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")


def test_formula_where_allows_single_blank_line_and_rejects_two():
    e_expr = omml_run("x")
    doc = new_doc()
    doc.write(
        """
        <formula id=eq1 omml=@e/>

        <where>
        *x* | величина
        </where>
        """,
        e=e_expr,
    )
    assert any("величина" in t for t in paragraphs(doc))

    with pytest.raises(MarkupError, match="сразу после <formula/>") as ei:
        parse("<formula omml=@e/>\n\n\n<where>\nx | y\n</where>")
    assert ei.value.line == 4


def test_formula_and_where_errors():
    with pytest.raises(MarkupError, match="ожидалась строка OMML"):
        new_doc().write("<formula omml=@bad/>", bad=123)
    with pytest.raises(MarkupError, match="ожидалась ссылка на объект"):
        parse('<formula omml="x"/>')
    with pytest.raises(MarkupError, match="должен быть самозакрывающимся"):
        parse("<formula omml=@e>\n</formula>")
    with pytest.raises(MarkupError, match="блок <where> пуст"):
        parse("<formula omml=@e/>\n<where>\n</where>")
    with pytest.raises(MarkupError, match="ожидалось 2 колонки"):
        parse("<formula omml=@e/>\n<where>\nтолько одна\n</where>")
    with pytest.raises(MarkupError, match="пустой символ"):
        parse("<formula omml=@e/>\n<where>\n | описание\n</where>")
    with pytest.raises(MarkupError, match="пустое описание"):
        parse("<formula omml=@e/>\n<where>\nx |   \n</where>")
    with pytest.raises(MarkupError, match="<fn> разрешена только в абзацах"):
        parse("<formula omml=@e/>\n<where>\nx<fn>1</fn> | описание\n</where>")
    with pytest.raises(MarkupError, match="сразу после <formula/>"):
        parse("<formula omml=@e/>\n<where>x | y</where>\n<where>z | w</where>")


# --- <appendix> --------------------------------------------------------------------------------------


def test_appendix_auto_and_explicit_codes_and_xml_equivalence(tmp_path):
    manual = new_doc()
    manual.add_heading("Основная часть", level=1)
    manual.add_text("Подробности приведены в приложениях А и В.")
    manual.add_appendix_heading("А", AppendixStatus.MANDATORY, "Схема работы")
    manual.add_text("Текст приложения А.")
    manual.add_table([["К"]], [["1"]], [80.0], caption_num="А.1")
    manual.add_appendix_heading("В", AppendixStatus.INFORMATIVE, "Дополнительные данные")

    marked = new_doc(numbering="by_section")
    marked.write(
        """
        # Основная часть

        Подробности приведены в приложениях <ref app:a/> и <ref app:v/>.

        <appendix id=app:a status=обязательное>Схема работы</appendix>

        Текст приложения А.

        <table widths="80">
        К
        ===
        1
        </table>

        <appendix id=app:v code=в status=справочное>Дополнительные данные</appendix>
        """
    )
    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")


def test_appendix_errors():
    with pytest.raises(MarkupError, match="обязателен атрибут «status»"):
        parse("<appendix>Заголовок</appendix>")
    with pytest.raises(MarkupError, match="допустимы значения"):
        parse("<appendix status=обычное>Заголовок</appendix>")
    with pytest.raises(MarkupError, match="запрещена"):
        parse("<appendix code=Ё status=обязательное>Заголовок</appendix>")
    with pytest.raises(MarkupError, match="не допускается в заголовках"):
        parse("<appendix status=обязательное>**Жирный**</appendix>")
    with pytest.raises(MarkupError, match="пуст"):
        parse("<appendix status=обязательное>\n</appendix>")


# --- <callout> & <call> ------------------------------------------------------------------------------


def test_callout_renders_paragraphs_and_width(tmp_path):
    doc = new_doc()
    doc.write(
        """
        <table id=t1 widths="100">
        A
        ===
        1
        </table>

        <callout title="Важное замечание" width=90>
        Первый **жирный** абзац со ссылкой <ref t1/>.

        Второй *курсивный* абзац -- проверка тире.
        </callout>
        """
    )
    assert len(doc.raw_doc.tables) == 2
    box = doc.raw_doc.tables[1]
    cell_texts = [p.text for p in box.cell(0, 0).paragraphs]
    assert cell_texts == [
        "Важное замечание",
        "Первый жирный абзац со ссылкой 1.",
        f"Второй курсивный абзац {doc.config.dash_char} проверка тире.",
    ]
    assert box.cell(0, 0).paragraphs[1].runs[1].bold is True


def test_callout_errors():
    with pytest.raises(MarkupError, match="обязателен атрибут «title»"):
        parse("<callout>\nтекст\n</callout>")
    with pytest.raises(MarkupError, match="тег <callout> пуст"):
        parse('<callout title="t">\n</callout>')
    with pytest.raises(MarkupError, match="без списков"):
        parse('<callout title="t">\n- пункт\n</callout>')
    with pytest.raises(MarkupError, match="без заголовков"):
        parse('<callout title="t">\n# Заголовок\n</callout>')
    with pytest.raises(MarkupError, match="без вложенных тегов-блоков"):
        parse('<callout title="t">\n<note>x</note>\n</callout>')
    with pytest.raises(MarkupError, match="<fn> разрешена только в абзацах"):
        parse('<callout title="t">\nтекст<fn>1</fn>\n</callout>')


def test_call_runs_python_hook_and_wraps_errors():
    def my_block(d):
        d.add_text("Вставлено из Python.")

    doc = new_doc()
    doc.write("До.\n\n<call fn=@hook/>\n\nПосле.", hook=my_block)
    assert paragraphs(doc) == ["До.", "Вставлено из Python.", "После."]

    with pytest.raises(MarkupError, match="ожидалась функция"):
        new_doc().write("<call fn=@hook/>", hook=42)

    def boom(_d):
        raise RuntimeError("сломалось")

    with pytest.raises(MarkupError, match="ошибка при выполнении функции: сломалось") as ei:
        new_doc().write("<call fn=@boom/>", boom=boom)
    assert (ei.value.line, ei.value.col) == (1, 10)


# --- НИР-теги ----------------------------------------------------------------------------------------


def test_nir_tags_xml_equivalence_and_validation(tmp_path):
    tp = NirTitlePageData(
        ministry=["Министерство науки"],
        org_full_name="Институт автоматизации",
        org_short_name="ИА",
        udk="004.4",
        nir_title="Разработка подсистемы разметки",
        report_title="Анализ и реализация GWML",
        year=2026,
    )
    execs = [
        ExecutorGroup("Исполнители:", [ExecutorEntry("Инженер", "И.И. Иванов", "раздел 1")]),
    ]
    abstr = NirAbstractData(
        keywords=["РАЗМЕТКА", "ДОКУМЕНТ"],
        paragraphs=["Отчёт посвящён описанию разметки GWML."],
        pages=12,
        tables=1,
    )
    terms = [("Разметка", "Декларативное описание документа.")]
    abbrs = [("GWML", "GOST Writer Markup Language.")]

    manual = new_doc()
    add_nir_title_page(manual, tp)
    add_executors_list(manual, execs, heading="КОМАНДА", in_toc=True)
    add_nir_abstract(manual, abstr)
    add_nir_terms(manual, terms)
    add_nir_abbreviations(manual, abbrs, in_toc=False)

    marked = new_doc()
    marked.write(
        """
        <title-page data=@tp/>
        <executors data=@ex heading="КОМАНДА" in-toc=yes/>
        <abstract data=@ab/>
        <terms data=@tr/>
        <abbreviations data=@abbr in-toc=no/>
        """,
        tp=tp,
        ex=execs,
        ab=abstr,
        tr=terms,
        abbr=abbrs,
    )
    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")


def test_nir_tag_errors():
    with pytest.raises(MarkupError, match="неизвестный атрибут «heading»"):
        parse('<title-page data=@tp heading="X"/>')
    with pytest.raises(MarkupError, match="ожидался объект NirTitlePageData"):
        new_doc().write("<title-page data=@bad/>", bad="nope")
    with pytest.raises(MarkupError, match="ожидался объект NirAbstractData"):
        new_doc().write("<abstract data=@bad/>", bad=123)
    with pytest.raises(MarkupError, match="ожидался ExecutorGroup или ExecutorEntry"):
        new_doc().write("<executors data=@bad/>", bad=["not_entry"])
    with pytest.raises(MarkupError, match="ожидалась пара строк"):
        new_doc().write("<terms data=@bad/>", bad=[("только один",)])


# --- t-strings (Python 3.14+, PEP 750) ---------------------------------------------------------------


@pytest.mark.skipif(sys.version_info < (3, 14), reason="PEP 750 t-strings require Python 3.14+")
def test_tstring_text_formatting_safe_substitution_and_objects(tmp_path):
    from string.templatelib import Interpolation, Template

    img = tmp_path / "plot.png"
    img.write_bytes(PNG)
    v_expr = omml_run("x")
    tp = NirTitlePageData(org_full_name="Тестовый институт", nir_title="Тема")
    rows_data = [["Альфа", 10], ["Бета", 20]]

    def add_extra(d):
        d.add_text("Хук сработал.")

    tmpl = Template(
        "\n    # ",
        Interpolation("Раздел с **звёздами**", "sec"),
        "\n\n    Опасный текст ",
        Interpolation("**не жирный** и <bad/> и -- и a|b", "raw"),
        ", число=",
        Interpolation(3.14159, "pi", None, ".2f"),
        ", repr=",
        Interpolation("hi", "s", "r", ""),
        ".\n\n    <p style=",
        Interpolation("no_indent", "st"),
        ">В абзаце сноска<fn>",
        Interpolation("Сноска с **буквальными** звёздами.", "fn"),
        "</fn>.</p>\n\n    <table id=",
        Interpolation("tab:t", "tid"),
        " title=",
        Interpolation("Таблица **буквально**", "tt"),
        ' widths="50 50" rows=',
        Interpolation(rows_data, "rows"),
        ">\n    Имя | Значение\n    </table>\n\n    <figure id=fig:t src=",
        Interpolation(img, "img"),
        " width=",
        Interpolation(95, "w"),
        ">Подпись ",
        Interpolation("**неразбираемая**", "cap"),
        "</figure>\n\n    <formula id=eq:t omml=",
        Interpolation(v_expr, "omml"),
        "/>\n\n    <code>\n    x = ",
        Interpolation(42, "n"),
        "\n    </code>\n\n    <call fn=",
        Interpolation(add_extra, "fn"),
        "/>\n\n    <title-page data=",
        Interpolation(tp, "tp"),
        "/>\n\n    Ссылка на таблицу <ref ",
        Interpolation("tab:t", "ref_id"),
        "/>.\n",
    )

    doc = new_doc()
    doc.write(tmpl)
    txt = paragraphs(doc)
    assert "Раздел с **звёздами**" in txt
    assert "Опасный текст **не жирный** и <bad/> и -- и a|b, число=3.14, repr='hi'." in txt
    assert "Таблица 1 — Таблица **буквально**" in txt
    assert "Рисунок 1 — Подпись **неразбираемая**" in txt
    assert "    x = 42" in txt or "x = 42" in txt
    assert "Хук сработал." in txt
    assert "Ссылка на таблицу 1." in txt
    assert doc.raw_doc.tables[0].cell(1, 0).text == "Альфа"
    assert doc.raw_doc.tables[0].cell(1, 1).text == "10"


@pytest.mark.skipif(sys.version_info < (3, 14), reason="PEP 750 t-strings require Python 3.14+")
def test_tstring_rejects_interpolation_in_tag_or_attr_names():
    from string.templatelib import Interpolation, Template

    doc = new_doc()
    with pytest.raises(MarkupError, match="имени тега"):
        doc.write(Template("<", Interpolation("p", "t"), ">x</p>"))
    with pytest.raises(MarkupError, match="имени тега"):
        doc.write(Template("текст <", Interpolation("sup", "t"), ">x</sup>"))
    with pytest.raises(MarkupError, match="имени атрибута"):
        doc.write(Template("<p ", Interpolation("style", "a"), "=normal>x</p>"))
