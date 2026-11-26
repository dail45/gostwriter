"""GWML, фаза 3: автонумерация, <ref/>, <fn>, тире, MarkupSpec и перенос состояния между write()."""

from __future__ import annotations

import base64
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

from gostwriter import MarkupSpec, create_document, presets
from gostwriter.config import ConfigError, dump_toml, load_config
from gostwriter.markup import MarkupError, parse
from gostwriter.markup.ast import Appendix, Formula, ObjRef, Text
from gostwriter.markup.numbering import MarkupState, assign
from tests.golden.normalize import extract_parts

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)
REPO_ROOT = Path(__file__).resolve().parents[2]
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def new_doc(*, numbering: str = "continuous", number_sep: str = ".", typographic_dash: bool = True):
    cfg = presets.gost_732_2017()
    cfg.elements.markup.numbering = numbering
    cfg.elements.markup.number_sep = number_sep
    cfg.elements.markup.typographic_dash = typographic_dash
    return create_document(cfg)


def paragraphs(doc) -> list[str]:
    return [p.text for p in doc.raw_doc.paragraphs]


def parts(doc, tmp_path: Path, name: str) -> dict[str, str]:
    out = tmp_path / f"{name}.docx"
    doc.save(out)
    return extract_parts(out.read_bytes())


# --- MarkupSpec: валидация и TOML -------------------------------------------------------------------


def test_markup_spec_validation_errors():
    cfg = presets.gost_732_2017()
    cfg.elements.markup.numbering = "per_chapter"
    with pytest.raises(ConfigError) as ei:
        cfg.validate()
    assert ei.value.path == "elements.markup.numbering"

    cfg2 = presets.gost_732_2017()
    cfg2.elements.markup.number_sep = ""
    with pytest.raises(ConfigError) as ei2:
        cfg2.validate()
    assert ei2.value.path == "elements.markup.number_sep"


def test_markup_spec_toml_round_trip():
    cfg = presets.gost_732_2017()
    diff_default = dump_toml(cfg, diff_only=True)
    assert "[elements.markup]" not in diff_default

    full = dump_toml(cfg, diff_only=False)
    assert "[elements.markup]" in full
    assert load_config(full).to_dict() == cfg.to_dict()

    cfg.elements.markup = MarkupSpec(numbering="by_section", number_sep="-", typographic_dash=False)
    diff_edited = dump_toml(cfg, diff_only=True)
    assert "[elements.markup]" in diff_edited
    loaded = load_config(diff_edited)
    assert loaded.elements.markup == cfg.elements.markup
    assert loaded.to_dict() == cfg.to_dict()


# --- режимы нумерации, n=, n=none, формулы и приложения ---------------------------------------------


def test_continuous_numbering_tables_and_figures(tmp_path):
    img = tmp_path / "f.png"
    img.write_bytes(PNG)
    doc = new_doc()
    doc.write(
        """
        # Раздел один

        См. таблицу <ref tab:1/>, таблицу <ref tab:2/> и рисунок <ref fig:1/>.

        <table id=tab:1 title="Первая" widths="50 50">
        A | B
        ===
        1 | 2
        </table>

        <figure id=fig:1 src=@img>Первый</figure>

        # Раздел два

        <table id=tab:2 title="Вторая" widths="50 50">
        A | B
        ===
        3 | 4
        </table>
        """,
        img=img,
    )
    txt = paragraphs(doc)
    assert "См. таблицу 1, таблицу 2 и рисунок 1." in txt
    assert "Таблица 1 — Первая" in txt
    assert "Таблица 2 — Вторая" in txt
    assert "Рисунок 1 — Первый" in txt


def test_by_section_numbering_resets_per_h1_and_ignores_h2_and_unnumbered(tmp_path):
    img = tmp_path / "f.png"
    img.write_bytes(PNG)
    doc = new_doc(numbering="by_section", number_sep=".")
    doc.write(
        """
        # ВВЕДЕНИЕ {unnumbered}

        # Раздел первый

        <table id=tab:1a widths="100">
        A
        ===
        1
        </table>

        ## Подраздел 1.1

        <table id=tab:1b widths="100">
        A
        ===
        2
        </table>

        <figure id=fig:1a src=@img>Схема</figure>

        # Раздел второй

        <table id=tab:2a widths="100">
        A
        ===
        3
        </table>

        Ссылки: <ref tab:1a/>, <ref tab:1b/>, <ref fig:1a/>, <ref tab:2a/>.
        """,
        img=img,
    )
    assert "Ссылки: 1.1, 1.2, 1.1, 2.1." in paragraphs(doc)


def test_by_section_custom_separator():
    doc = new_doc(numbering="by_section", number_sep="-")
    doc.write(
        """
        # Раздел

        <table id=t widths="100">
        A
        ===
        1
        </table>

        Номер <ref t/>.
        """
    )
    assert "Номер 1-1." in paragraphs(doc)


def test_by_section_object_before_first_numbered_h1_is_error():
    doc = new_doc(numbering="by_section")
    with pytest.raises(MarkupError, match="до первого нумерованного раздела") as ei:
        doc.write(
            """
            # ВВЕДЕНИЕ {unnumbered}

            <table widths="100">
            A
            ===
            1
            </table>
            """
        )
    assert ei.value.line == 4


def test_by_section_explicit_n_allowed_before_h1():
    doc = new_doc(numbering="by_section")
    doc.write(
        """
        <table id=t n="0.1" title="Вводная" widths="100">
        A
        ===
        1
        </table>

        Ссылка <ref t/>.
        """
    )
    assert "Таблица 0.1 — Вводная" in paragraphs(doc)
    assert "Ссылка 0.1." in paragraphs(doc)


def test_explicit_n_and_n_none_do_not_advance_counter(tmp_path):
    img = tmp_path / "f.png"
    img.write_bytes(PNG)
    doc = new_doc()
    doc.write(
        """
        <table id=t1 widths="100">
        A
        ===
        1
        </table>

        <table id=t_custom n="99" title="Особая" widths="100">
        A
        ===
        2
        </table>

        <table id=t_none n=none widths="100">
        A
        ===
        3
        </table>

        <table id=t2 widths="100">
        A
        ===
        4
        </table>

        <figure id=f1 src=@img>Один</figure>
        <figure n="7" src=@img>Семь</figure>
        <figure id=f_none n=none src=@img>Без номера</figure>
        <figure id=f2 src=@img>Два</figure>

        Номера: <ref t1/>, <ref t_custom/>, <ref t2/>; рисунки: <ref f1/>, <ref f2/>.
        """,
        img=img,
    )
    txt = paragraphs(doc)
    assert "Номера: 1, 99, 2; рисунки: 1, 2." in txt
    assert "Таблица 99 — Особая" in txt


def test_assign_formulas_and_appendices_and_mix_with_by_section():
    nodes = [
        *parse("# Раздел 1\n\n<table id=t1 widths='100'>\nA\n===\n1\n</table>"),
        Formula(line=10, id="eq1", omml=ObjRef("e", 10, 1)),
        Formula(line=11, id="eq_skip", n="0", omml=ObjRef("e", 11, 1)),
        Formula(line=12, id="eq_none", no_number=True, omml=ObjRef("e", 12, 1)),
        Formula(line=13, id="eq2", omml=ObjRef("e", 13, 1)),
        Appendix(line=20, status="обязательное", title=[Text("Первое")], id="app1"),
        *parse("<table id=ta1 widths='100'>\nA\n===\n1\n</table>"),
        Formula(line=25, id="eqa1", omml=ObjRef("e", 25, 1)),
        Appendix(line=30, status="справочное", title=[Text("Второе")], id="app2"),
        *parse("<table id=tb1 widths='100'>\nA\n===\n1\n</table>"),
        Appendix(line=40, code="Г", status="рекомендуемое", title=[Text("Явный")], id="app_g"),
        *parse("<table id=tg1 widths='100'>\nA\n===\n1\n</table>"),
        *parse("# Раздел 2\n\n<table id=t2 widths='100'>\nA\n===\n1\n</table>"),
    ]
    state = MarkupState()
    assign(nodes, state, MarkupSpec(numbering="by_section", number_sep="."))
    assert state.ids["t1"] == ("table", "1.1")
    assert state.ids["eq1"] == ("formula", "1.1")
    assert state.ids["eq_skip"] == ("formula", "0")
    assert state.ids["eq_none"] == ("formula", None)
    assert state.ids["eq2"] == ("formula", "1.2")
    assert state.ids["app1"] == ("appendix", "А")
    assert state.ids["ta1"] == ("table", "А.1")
    assert state.ids["eqa1"] == ("formula", "А.1")
    assert state.ids["app2"] == ("appendix", "Б")
    assert state.ids["tb1"] == ("table", "Б.1")
    assert state.ids["app_g"] == ("appendix", "Г")
    assert state.ids["tg1"] == ("table", "Г.1")
    assert state.ids["t2"] == ("table", "2.1")


def test_ref_to_appendix_resolves_to_code():
    nodes = [
        Appendix(line=1, status="обязательное", title=[Text("Материалы")], id="app:mat"),
        *parse("См. приложение <ref app:mat/>."),
    ]
    state = MarkupState()
    assign(nodes, state, MarkupSpec())
    doc = new_doc()
    from gostwriter.markup.render import _Content

    c = _Content(doc.config, state.ids)
    assert c.plain(nodes[1].content, nodes[1].line) == "См. приложение А."


# --- ссылки, дубли, ошибки позиций -------------------------------------------------------------------


def test_refs_in_headings_captions_cells_lists_notes_and_footnotes(tmp_path):
    img = tmp_path / "f.png"
    img.write_bytes(PNG)
    doc = new_doc()
    doc.write(
        """
        # Раздел про таблицу <ref tab:a/>

        Абзац со сноской<fn>См. рисунок <ref fig:a/>.</fn>.

        - пункт про <ref tab:a/>

        <note>В таблице <ref tab:a/> приведены данные.</note>

        <table id=tab:a title="Сравнение с <ref fig:a/>" widths="50 50">
        Колонка | <ref fig:a/>
        ===
        Значение | см. <ref tab:a/>
        <notes>Примечание к <ref fig:a/>.</notes>
        </table>

        <figure id=fig:a src=@img>Подпись для <ref tab:a/></figure>
        """,
        img=img,
    )
    txt = paragraphs(doc)
    assert "Раздел про таблицу 1" in txt
    assert "Таблица 1 — Сравнение с 1" in txt
    assert "Рисунок 1 — Подпись для 1" in txt
    assert "Примечание — В таблице 1 приведены данные." in txt


def test_duplicate_id_raises_at_duplicate_line():
    doc = new_doc()
    with pytest.raises(MarkupError, match="повторяющийся id «x»") as ei:
        doc.write(
            """
            <table id=x widths="100">
            A
            ===
            1
            </table>

            <table id=x widths="100">
            B
            ===
            2
            </table>
            """
        )
    assert ei.value.line == 8


def test_dangling_ref_and_ref_to_n_none_error_positions():
    doc = new_doc()
    with pytest.raises(MarkupError, match="неизвестный id «missing»") as ei:
        doc.write("строка 1\n\nсм. <ref missing/>.")
    assert (ei.value.line, ei.value.col) == (3, 5)

    with pytest.raises(MarkupError, match="нет номера \\(n=none\\)") as ei2:
        doc.write(
            """
            <table id=t n=none widths="100">
            A
            ===
            1
            </table>

            см. <ref t/>.
            """
        )
    assert (ei2.value.line, ei2.value.col) == (8, 5)


def test_state_persists_across_multiple_write_calls():
    doc = new_doc(numbering="by_section")
    doc.write(
        """
        # Первый раздел

        <table id=t1 widths="100">
        A
        ===
        1
        </table>
        """
    )
    doc.write(
        """
        Второй вызов продолжает раздел: <ref t1/>.

        <table id=t2 widths="100">
        A
        ===
        2
        </table>

        Новая таблица: <ref t2/>.
        """
    )
    doc.write(
        """
        # Второй раздел

        <table id=t3 widths="100">
        A
        ===
        3
        </table>

        Таблица нового раздела: <ref t3/>.
        """
    )
    txt = paragraphs(doc)
    assert "Второй вызов продолжает раздел: 1.1." in txt
    assert "Новая таблица: 1.2." in txt
    assert "Таблица нового раздела: 2.1." in txt

    with pytest.raises(MarkupError, match="повторяющийся id «t1»"):
        doc.write('<table id=t1 widths="100">\nA\n===\n1\n</table>')

    # Неудавшийся вызов не должен испортить состояние: следующая таблица по-прежнему 2.2
    doc.write('<table id=t4 widths="100">\nA\n===\n4\n</table>\n\nИтог: <ref t4/>.')
    assert "Итог: 2.2." in paragraphs(doc)


# --- тире --------------------------------------------------------------------------------------------


def test_dash_replacement_em_range_escaped_multiline_and_disabled():
    doc = new_doc()
    doc.write(
        r"""
        Тире -- знак; диапазон 1--5; буква a--b; три --- и старт --; экран \-- и 1\--2.

        Перенос
        -- на новой строке и в конце --
        строки.
        """
    )
    dash = doc.config.dash_char
    rdash = doc.config.range_dash_char
    txt = paragraphs(doc)
    assert txt[0] == f"Тире {dash} знак; диапазон 1{rdash}5; буква a--b; три --- и старт --; экран -- и 1--2."
    assert txt[1] == f"Перенос {dash} на новой строке и в конце {dash} строки."

    doc_off = new_doc(typographic_dash=False)
    doc_off.write("Тире -- знак и 1--5.")
    assert paragraphs(doc_off) == ["Тире -- знак и 1--5."]


# --- сноски <fn> -------------------------------------------------------------------------------------


def test_footnote_middle_of_paragraph_run_order_and_xml(tmp_path):
    doc = new_doc()
    doc.write(
        """
        <table id=tab:x widths="100">
        A
        ===
        1
        </table>

        Начало **жирное**<fn>Сноска про таблицу <ref tab:x/> -- важно.</fn> и *конец*.

        <fn>Сразу в начале.</fn> После первой<fn>Вторая.</fn>.

        <p align=center>Центр<fn>В теге p.</fn> хвост.</p>

        <point>Пункт<fn>В пункте.</fn> продолжение.</point>
        """
    )
    out = tmp_path / "fn.docx"
    doc.save(out)
    p = next(par for par in doc.raw_doc.paragraphs if "Начало" in par.text)
    seq = []
    for r in p.runs:
        fn_refs = r._r.findall(f"{W_NS}footnoteReference")
        if fn_refs:
            seq.append(("FN", fn_refs[0].get(f"{W_NS}id")))
        else:
            seq.append((r.text, bool(r.bold), bool(r.italic)))
    assert seq == [
        ("Начало ", False, False),
        ("жирное", True, False),
        ("FN", "1"),
        (" и ", False, False),
        ("конец", False, True),
        (".", False, False),
    ]

    # Сноска в самом начале абзаца (пустой seg0)
    p_start = next(par for par in doc.raw_doc.paragraphs if "После первой" in par.text)
    assert p_start.runs[0]._r.findall(f"{W_NS}footnoteReference")
    assert p_start.runs[1].text == " После первой"
    assert p_start.runs[2]._r.findall(f"{W_NS}footnoteReference")
    assert p_start.runs[3].text == "."

    # Проверяем XML части сносок
    extracted = extract_parts(out.read_bytes())
    footnotes_xml = extracted["word/footnotes.xml"]
    root = ET.fromstring(footnotes_xml)
    texts = [
        "".join(t.text or "" for t in fn.iter(f"{W_NS}t"))
        for fn in root.findall(f"{W_NS}footnote")
        if fn.get(f"{W_NS}id") not in ("-1", "0")
    ]
    assert texts[0].endswith(f"Сноска про таблицу 1 {doc.config.dash_char} важно.")
    assert texts[1].endswith("Сразу в начале.")
    assert texts[2].endswith("Вторая.")
    assert texts[3].endswith("В теге p.")
    assert texts[4].endswith("В пункте.")


@pytest.mark.parametrize(
    "bad,msg",
    [
        ("Текст<fn>**жирный**</fn>.", "допускается внутри <fn>"),
        ("Текст<fn>`код`</fn>.", "допускается внутри <fn>"),
        ("Текст<fn>x<sup>2</sup></fn>.", "допускается внутри <fn>"),
        ("Текст<fn></fn>.", "пустая сноска"),
        ("Текст<fn>   </fn>.", "пустая сноска"),
        ("- элемент<fn>сноска</fn>", "разрешена только в абзацах"),
        ('<table widths="100">\nA<fn>x</fn>\n===\n1\n</table>', "разрешена только в абзацах"),
    ],
)
def test_footnote_errors(bad, msg):
    with pytest.raises(MarkupError, match=msg):
        new_doc().write(bad)


# --- эквивалентность mini_example (превью теста фазы 6) ---------------------------------------------


def test_mini_example_xml_equivalence(tmp_path):
    chart = REPO_ROOT / "assets" / "generated" / "fig_chart1.png"
    assert chart.is_file()

    def make_cfg():
        cfg = presets.gost_732_2017()
        cfg.styles.derive(
            "normal",
            "small_text",
            name="Текст мелкий",
            style_id="GostSmallText",
            base="normal",
            run={"size_pt": 12},
            para={"line_spacing": 1.0, "first_line_cm": 0.0, "space_before_pt": 2.0},
        )
        return cfg

    # Сборка (а): вручную через add_* (в точности как в scripts/mini_example.py)
    manual = create_document(make_cfg())
    manual.add_heading("Результаты пилотного запуска", level=1)
    manual.add_text(
        "В течение рабочей недели служба поддержки обрабатывала заявки по новой схеме. "
        "Основные изменения процесса:"
    )
    manual.add_dash_list([
        "заявки распределяются автоматически по загрузке операторов",
        "срочные обращения выделяются в отдельную очередь",
        "ответ клиенту фиксируется в карточке заявки",
    ])
    manual.add_text("Сводные показатели приведены в таблице 1.")
    manual.add_table(
        [
            ["Показатель", "Неделя 1", "", "Неделя 2", ""],
            ["", "до", "после", "до", "после"],
        ],
        [
            ["Среднее время ответа, мин", "42", "19", "40", "17"],
            ["Доля заявок, закрытых за сутки, %", "71", "88", "73", "93"],
        ],
        [65.0, 25.0, 25.0, 25.0, 25.0],
        header_merges=[(0, 0, 1, 0), (0, 1, 0, 2), (0, 3, 0, 4)],
        col_aligns=["left", "center", "center", "center", "center"],
        caption_num="1",
        caption_title="Показатели обработки заявок",
        add_trailing_spacer=False,
    )
    manual.add_text("Источник: журнал заявок службы поддержки.", style="small_text")
    manual.add_text("Распределение заявок по дням недели показано на рисунке 1.")
    manual.add_figure(chart, "Количество заявок по дням недели", number="1", width_mm=120.0)

    # Сборка (б): через GWML (docs/design/markup_v1_plan.md §1)
    marked = create_document(make_cfg())
    marked.write(
        """
        # Результаты пилотного запуска

        В течение рабочей недели служба поддержки обрабатывала заявки по новой схеме.
        Основные изменения процесса:

        - заявки распределяются автоматически по загрузке операторов
        - срочные обращения выделяются в отдельную очередь
        - ответ клиенту фиксируется в карточке заявки

        Сводные показатели приведены в таблице <ref tab:kpi/>.

        <table id=tab:kpi title="Показатели обработки заявок" widths="65 25 25 25 25" align="l c c c c" spacer=no>
        Показатель                         | Неделя 1 | <     | Неделя 2 | <
        ^                                  | до       | после | до       | после
        ===
        Среднее время ответа, мин          | 42       | 19    | 40       | 17
        Доля заявок, закрытых за сутки, %  | 71       | 88    | 73       | 93
        </table>
        <p style=small_text>Источник: журнал заявок службы поддержки.</p>

        Распределение заявок по дням недели показано на рисунке <ref fig:days/>.

        <figure id=fig:days src=@chart width=120>Количество заявок по дням недели</figure>
        """,
        chart=chart,
    )

    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")
