"""GWML, фаза 2: рендер таблиц и рисунков (doc.write), объекты @name, эквивалентность mini_example."""

from __future__ import annotations

import base64
from pathlib import Path

import pytest
from docx.shared import Mm

from gostwriter import Span, create_document, presets
from gostwriter.markup import MarkupError
from gostwriter.markup.objects import ObjectResolver
from tests.golden.normalize import extract_parts

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)

# Таблица из mini_example (docs/design/markup_v1_plan.md §1), с явным номером n=1.
MINI_TABLE = """
<table id=tab:kpi n=1 title="Показатели обработки заявок" widths="65 25 25 25 25" align="l c c c c" spacer=no>
Показатель                         | Неделя 1 | <     | Неделя 2 | <
^                                  | до       | после | до       | после
===
Среднее время ответа, мин          | 42       | 19    | 40       | 17
Доля заявок, закрытых за сутки, %  | 71       | 88    | 73       | 93
</table>
"""


def new_doc():
    return create_document(presets.gost_732_2017())


def parts(doc, tmp_path, name):
    out = tmp_path / f"{name}.docx"
    doc.save(out)
    return extract_parts(out.read_bytes())


def spy(doc, method):
    """Записывать вызовы ``doc.<method>`` (args, kwargs), не меняя поведение."""
    calls = []
    original = getattr(doc, method)

    def wrapper(*args, **kwargs):
        calls.append((args, kwargs))
        return original(*args, **kwargs)

    setattr(doc, method, wrapper)
    return calls


def paragraphs(doc):
    return [p.text for p in doc.raw_doc.paragraphs]


# --- mini_example ------------------------------------------------------------------------------------


def test_mini_example_table_arguments():
    doc = new_doc()
    calls = spy(doc, "add_table")
    doc.write(MINI_TABLE)
    ((args, kwargs),) = calls
    headers, rows, widths = args
    assert headers == [["Показатель", "Неделя 1", "", "Неделя 2", ""], ["", "до", "после", "до", "после"]]
    assert rows == [
        ["Среднее время ответа, мин", "42", "19", "40", "17"],
        ["Доля заявок, закрытых за сутки, %", "71", "88", "73", "93"],
    ]
    assert widths == [65.0, 25.0, 25.0, 25.0, 25.0]
    assert kwargs == {
        "caption_num": "1",
        "caption_title": "Показатели обработки заявок",
        "header_merges": [(0, 0, 1, 0), (0, 1, 0, 2), (0, 3, 0, 4)],
        "col_aligns": ["left", "center", "center", "center", "center"],
        "add_trailing_spacer": False,
    }


def test_mini_example_table_xml_equals_manual_add_table(tmp_path):
    marked = new_doc()
    marked.write(MINI_TABLE)

    manual = new_doc()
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
    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")


def test_mini_example_figure_xml_equals_manual_add_figure(tmp_path):
    img = tmp_path / "chart.png"
    img.write_bytes(PNG)
    marked = new_doc()
    marked.write("<figure id=fig:days n=1 src=@img width=120>Количество заявок по дням недели</figure>", img=img)
    manual = new_doc()
    manual.add_figure(img, "Количество заявок по дням недели", number="1", width_mm=120.0)
    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")


# --- таблица: аргументы и ошибки ---------------------------------------------------------------------


def test_table_optional_arguments_are_passed_only_when_set():
    doc = new_doc()
    calls = spy(doc, "add_table")
    doc.write('<table widths="50 50" n=none>\nA | B\n===\n1 | 2\n</table>')
    ((args, kwargs),) = calls
    assert kwargs == {} and args[2] == [50.0, 50.0]


def test_table_all_attributes_are_mapped():
    doc = new_doc()
    calls = spy(doc, "add_table")
    doc.write(
        '<table n=4 title="Т" continuation="Продолжение" unit="в %" widths="* 40" align="r j" '
        "no-bottom-border no-inner-h split-after=1 repeat=1 spacer=yes>\n"
        "A | B\n===\n1 | **2**\n<notes>\n- первая\n- вторая\n</notes>\n</table>"
    )
    ((args, kwargs),) = calls
    assert args[2] == [doc.config.body_width_mm - 40.0, 40.0]
    assert kwargs["caption_num"] == "4" and kwargs["caption_title"] == "Т"
    assert kwargs["continuation_label"] == "Продолжение" and kwargs["unit_right"] == "в %"
    assert kwargs["col_aligns"] == ["right", "justify"]
    assert kwargs["no_bottom_border"] is True and kwargs["no_inner_h"] is True
    assert kwargs["double_split_after_col"] == 1 and kwargs["header_rows_count"] == 1
    assert kwargs["add_trailing_spacer"] is True
    assert kwargs["footer_notes"] == ["первая", "вторая"]
    assert args[1] == [["1", [Span("2", bold=True)]]]


def test_table_n_none_and_explicit_n():
    doc = new_doc()
    calls = spy(doc, "add_table")
    doc.write('<table n=none widths="10">\nA\n===\n1\n</table>\n<table n=3 widths="10">\nA\n===\n1\n</table>')
    assert "caption_num" not in calls[0][1]
    assert calls[1][1]["caption_num"] == "3"


def test_table_with_n_none_has_no_caption_paragraph():
    doc = new_doc()
    doc.write('<table n=none widths="10">\nA\n===\n1\n</table>')
    assert not any(t.startswith("Таблица") for t in paragraphs(doc))


def test_table_title_without_number_is_error():
    with pytest.raises(MarkupError, match="есть title, но нет номера") as ei:
        new_doc().write('\n<table n=none title="Имя" widths="10">\nA\n===\n1\n</table>')
    assert ei.value.line == 2


def test_table_widths_overflow_reports_sum_and_line():
    with pytest.raises(MarkupError, match=r"сумма ширин 200 мм больше ширины полосы набора") as ei:
        new_doc().write('текст\n\n<table widths="100 100">\nA | B\n===\n1 | 2\n</table>')
    assert ei.value.line == 3


def test_table_star_without_room_is_error():
    with pytest.raises(MarkupError, match="на «\\*» не осталось места"):
        new_doc().write('<table widths="170 *">\nA | B\n===\n1 | 2\n</table>')


# --- слияния тела ------------------------------------------------------------------------------------


BODY_MERGE = """
<table n=1 title="Слияния" widths="30 30 30">
A | B | C
===
x | y | <
^ | z | w
p | q | r
<notes>
- примечание
</notes>
</table>
"""


def test_body_merges_are_applied_with_header_offset():
    doc = new_doc()
    doc.write(BODY_MERGE)
    (tbl,) = doc.raw_doc.tables
    xml = tbl._tbl.xml
    # строки: 1 шапка + 3 тела + 1 примечания
    assert len(tbl.rows) == 5
    assert xml.count("<w:vMerge") == 2                 # restart + continue (x / ^)
    assert xml.count('<w:gridSpan w:val="2"/>') == 1   # «y | <»
    assert xml.count('<w:gridSpan w:val="3"/>') == 1   # строка примечаний
    # объединённые «y» и «<»: строка тела 0 = индекс 1
    row1 = tbl.rows[1]
    assert row1.cells[1]._tc == row1.cells[2]._tc and row1.cells[1].text == "y"
    assert len(row1.cells[1].paragraphs) == 1  # лишние абзацы после слияния убраны
    # «x» и «^»: вертикальное слияние тела 0 и 1 = индексы 1 и 2
    assert tbl.rows[1].cells[0]._tc == tbl.rows[2].cells[0]._tc and tbl.rows[2].cells[0].text == "x"
    # шапка не затронута, остальные ячейки на месте
    assert [c.text for c in tbl.rows[0].cells] == ["A", "B", "C"]
    assert tbl.rows[2].cells[1].text == "z" and tbl.rows[2].cells[2].text == "w"
    assert [c.text for c in tbl.rows[3].cells] == ["p", "q", "r"]
    assert "примечание" in tbl.rows[4].cells[0].text


def test_body_merge_horizontal_only_has_no_vmerge():
    doc = new_doc()
    doc.write('<table widths="30 30">\nA | B\n===\nx | <\n</table>')
    (tbl,) = doc.raw_doc.tables
    assert "gridSpan" in tbl._tbl.xml and "vMerge" not in tbl._tbl.xml


# --- rows=@obj ---------------------------------------------------------------------------------------


ROWS_TABLE = '<table n=1 rows=@data widths="40 40">\nA | B\n===\n</table>'


def test_rows_object_numbers_become_strings_and_spans_are_kept():
    doc = new_doc()
    calls = spy(doc, "add_table")
    span = Span("s", bold=True)
    doc.write(ROWS_TABLE, data=[[1, 2.5], ["txt", span], ("a", ["b", span])])
    rows = calls[0][0][1]
    assert rows == [["1", "2.5"], ["txt", span], ["a", ["b", span]]]


def test_rows_object_without_separator_whole_grid_is_header():
    doc = new_doc()
    calls = spy(doc, "add_table")
    doc.write('<table n=1 rows=@d widths="40 40">\nA | B\nC | D\n</table>', d=[["1", "2"]])
    headers, rows, _ = calls[0][0]
    assert headers == [["A", "B"], ["C", "D"]] and rows == [["1", "2"]]


@pytest.mark.parametrize(
    "data,msg",
    [
        ([[1, 2, 3]], r"@data\[0\]: в строке 3 ячеек, а колонок в таблице: 2"),
        ([[1, 2], [1]], r"@data\[1\]: в строке 1 ячеек"),
        ("строка", "ожидался список строк"),
        ([["a", "b"], "ab"], r"@data\[1\]: строка должна быть списком ячеек"),
        ([[True, 1]], "bool не поддерживается"),
        ([[None, 1]], "ячейка должна быть строкой"),
        (42, "@data: ожидался список строк"),
    ],
)
def test_rows_object_errors(data, msg):
    with pytest.raises(MarkupError, match=msg):
        new_doc().write(ROWS_TABLE, data=data)


def test_rows_unknown_object_is_error():
    with pytest.raises(MarkupError, match="неизвестный объект @data") as ei:
        new_doc().write("\n" + ROWS_TABLE)
    assert ei.value.line == 2


# --- рисунки -----------------------------------------------------------------------------------------


def test_figure_from_relative_path_and_width(tmp_path):
    (tmp_path / "img").mkdir()
    (tmp_path / "img" / "c.png").write_bytes(PNG)
    doc = new_doc()
    doc.write("<figure n=1 src=img/c.png width=100>Подпись</figure>", base_dir=tmp_path)
    assert len(doc.raw_doc.inline_shapes) == 1 and doc.raw_doc.inline_shapes[0].width == Mm(100)
    assert paragraphs(doc)[-1] == "Рисунок 1 — Подпись"


def test_figure_from_path_object_and_absolute_string(tmp_path):
    img = tmp_path / "c.png"
    img.write_bytes(PNG)
    doc = new_doc()
    doc.write("<figure src=@p>A</figure>\n<figure src=@s>B</figure>", p=img, s=str(img))
    assert len(doc.raw_doc.inline_shapes) == 2


def test_figure_from_savefig_object_without_matplotlib(tmp_path):
    class FakeFigure:
        def __init__(self):
            self.paths = []
            self.closed = False

        def savefig(self, path):
            self.paths.append(Path(path))
            Path(path).write_bytes(PNG)

        def close(self):  # pragma: no cover - не должно вызываться
            self.closed = True

    fig = FakeFigure()
    doc = new_doc()
    doc.write("<figure n=1 src=@chart>Из объекта</figure>", chart=fig)
    assert len(doc.raw_doc.inline_shapes) == 1 and not fig.closed
    assert fig.paths[0].name == "fig1.png"
    assert not fig.paths[0].exists()  # временный каталог удалён после write()


def test_figure_numbering_of_temp_files_and_cleanup(tmp_path):
    seen = []

    def draw(path):
        seen.append(Path(path))
        Path(path).write_bytes(PNG)

    doc = new_doc()
    doc.write("<figure src=@a>1</figure>\n<figure src=@b>2</figure>", a=draw, b=draw)
    assert [p.name for p in seen] == ["fig1.png", "fig2.png"]
    assert not any(p.exists() for p in seen)


def test_figure_temp_dir_is_removed_on_error(tmp_path):
    seen = []

    def draw(path):
        seen.append(Path(path))
        Path(path).write_bytes(PNG)

    with pytest.raises(MarkupError):
        new_doc().write("<figure src=@a>1</figure>\n<figure src=nofile.png>2</figure>", a=draw, base_dir=tmp_path)
    assert seen and not seen[0].exists()


def test_figure_callable_must_create_the_file():
    with pytest.raises(MarkupError, match="@chart: функция не создала файл"):
        new_doc().write("<figure src=@chart>x</figure>", chart=lambda path: None)


def test_figure_callable_exception_is_wrapped():
    def boom(path):
        raise RuntimeError("плохо")

    with pytest.raises(MarkupError, match="@chart: ошибка при создании картинки: плохо"):
        new_doc().write("<figure src=@chart>x</figure>", chart=boom)


def test_figure_missing_file_is_error(tmp_path):
    with pytest.raises(MarkupError, match="файл рисунка не найден") as ei:
        new_doc().write("\n<figure src=none.png>x</figure>", base_dir=tmp_path)
    assert ei.value.line == 2


def test_figure_wrong_object_type_message():
    with pytest.raises(MarkupError) as ei:
        new_doc().write("<figure src=@chart>x</figure>", chart=5)
    assert "@chart: ожидалась картинка (путь, matplotlib Figure или функция), получено int" in str(ei.value)


def test_figure_unknown_object():
    with pytest.raises(MarkupError, match="неизвестный объект @nope"):
        new_doc().write("<figure src=@nope>x</figure>", other=1)


def test_figure_legend_and_note(tmp_path):
    img = tmp_path / "c.png"
    img.write_bytes(PNG)
    doc = new_doc()
    doc.write(
        "<figure n=2 src=@i>\nПодпись\n<legend>\n1 — первый\n</legend>\n<note>Смотри **тут**</note>\n</figure>",
        i=img,
    )
    texts = paragraphs(doc)
    assert any(t == "1 — первый" for t in texts)
    assert any(t.startswith("Примечание") and t.endswith("Смотри тут") for t in texts)
    assert texts[-1] == "Рисунок 2 — Подпись"


def test_figure_arguments_are_passed_only_when_set(tmp_path):
    img = tmp_path / "c.png"
    img.write_bytes(PNG)
    doc = new_doc()
    calls = spy(doc, "add_figure")
    doc.write("<figure src=@i n=none>Подпись</figure>", i=img)
    ((args, kwargs),) = calls
    assert args == (img, "Подпись") and kwargs == {}


def test_figure_n_none(tmp_path):
    img = tmp_path / "c.png"
    img.write_bytes(PNG)
    doc = new_doc()
    calls = spy(doc, "add_figure")
    doc.write("<figure n=none src=@i>Подпись</figure>", i=img)
    assert "number" not in calls[0][1]


# --- ObjectResolver напрямую -------------------------------------------------------------------------


def test_resolver_omml_and_function_validators():
    from gostwriter.markup.ast import ObjRef

    ref = ObjRef("x", 3, 4)
    with ObjectResolver({"x": "<m:r/>"}) as r:
        assert r.omml(ref) == "<m:r/>"
        with pytest.raises(MarkupError, match="ожидалась функция") as ei:
            r.function(ref)
        assert (ei.value.line, ei.value.col) == (3, 4)
    with ObjectResolver({"x": 1}) as r:
        with pytest.raises(MarkupError, match="ожидалась строка OMML"):
            r.omml(ref)
    with ObjectResolver({"x": print}) as r:
        assert r.function(ref) is print
