"""GWML, фаза 2: сетка таблицы, слияния, widths/align, разбор <table>/<notes>/<figure> (без документа)."""

from __future__ import annotations

import pytest

from gostwriter.markup import MarkupError, parse
from gostwriter.markup.ast import MERGE_LEFT, MERGE_UP, Figure, Styled, Table
from gostwriter.markup.tables import (
    parse_aligns,
    parse_grid,
    parse_widths,
    resolve_merges,
    resolve_widths,
    split_row,
)


def txt(inlines) -> str:
    return "".join(txt(n.children) if hasattr(n, "children") else getattr(n, "text", "<?>") for n in inlines)


def grid(*lines, rows_obj=False):
    return parse_grid([(i + 1, line) for i, line in enumerate(lines)], has_rows_obj=rows_obj, tag_line=0)


def table(text):
    (node,) = parse(text)
    assert isinstance(node, Table)
    return node


def err(fn, msg, *, line=None, col=None):
    with pytest.raises(MarkupError, match=msg) as ei:
        fn()
    if line is not None:
        assert ei.value.line == line
    if col is not None:
        assert ei.value.col == col
    return ei.value


# --- разбиение строки --------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,expected",
    [
        ("a | b | c", ["a", "b", "c"]),
        ("  a  |b|   c ", ["a", "b", "c"]),
        ("a \\| b | c", ["a \\| b", "c"]),
        ("a | | c", ["a", "", "c"]),
        ("a |", ["a", ""]),
        ("одна", ["одна"]),
        ("\\\\| x", ["\\\\", "x"]),
    ],
)
def test_split_row(text, expected):
    assert [c for c, _col in split_row(text)] == expected


def test_split_row_columns():
    assert [col for _c, col in split_row("ab | cd")] == [1, 6]


# --- сетка -------------------------------------------------------------------------------------------


def test_grid_header_body_and_cells():
    g = grid("A | B", "===", "1 | **2**", "3 | 4")
    assert g.ncols == 2 and len(g.header) == 1 and len(g.body) == 2
    assert txt(g.header[0][0].content) == "A"
    assert isinstance(g.body[0][1].content[0], Styled) and g.body[0][1].content[0].bold


def test_grid_separator_with_more_equals():
    assert grid("A | B", "=======", "1 | 2").body is not None


def test_grid_without_separator_is_all_header_when_rows_obj():
    g = grid("A | B", "C | D", rows_obj=True)
    assert g.body is None and len(g.header) == 2


def test_grid_separator_with_empty_body_and_rows_obj():
    g = grid("A | B", "===", rows_obj=True)
    assert g.body == []


def test_grid_literal_markers_and_pipe_escapes():
    g = grid("\\< | \\^ | a\\|b", "===", "x | y | z")
    assert [txt(c.content) for c in g.header[0]] == ["<", "^", "a|b"]
    assert g.header_merges == []


def test_grid_markers_become_merge_cells():
    g = grid("a | b", "===", "1 | <")
    assert g.body[0][1].content is MERGE_LEFT
    g = grid("a | b", "===", "1 | 2", "^ | 3")
    assert g.body[1][0].content is MERGE_UP


@pytest.mark.parametrize(
    "lines,rows_obj,msg,line",
    [
        (["a | b", "===", "x | y", "===", "p | q"], False, "ровно один", 4),
        (["===", "x | y"], False, "шапка таблицы пуста", 1),
        (["a | b", "", "===", "x | y"], False, "пустая строка внутри таблицы", 2),
        (["a | b", "===", "x"], False, "в строке 1 колонок, ожидалось 2", 3),
        (["a | b | c", "d | e"], True, "в строке 2 колонок, ожидалось 3", 2),
        (["a | b", "c | d"], False, "нет разделителя «===»", 0),
        (["a | b", "==="], False, "нет строк тела", 2),
        ([], False, "таблица пуста", 0),
    ],
)
def test_grid_errors(lines, rows_obj, msg, line):
    err(lambda: grid(*lines, rows_obj=rows_obj), msg, line=line)


def test_grid_body_rows_and_rows_obj_conflict():
    err(lambda: grid("a | b", "===", "x | y", rows_obj=True), "и в разметке, и в rows", line=3)


def test_grid_cell_fn_is_forbidden():
    err(lambda: grid("a | <fn>x</fn>", "===", "1 | 2"), "<fn> разрешена только в абзацах", line=1)


# --- слияния -----------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "lines,boxes",
    [
        (["a | b | <"], [(0, 1, 0, 2)]),
        (["a | <", "^ | <"], [(0, 0, 1, 1)]),
        (["a | <", "^ | ^"], [(0, 0, 1, 1)]),
        (["a | b", "^ | c"], [(0, 0, 1, 0)]),
        (["a | < | <", "b | c | d"], [(0, 0, 0, 2)]),
        (["a | b | c", "^ | ^ | ^"], [(0, 0, 1, 0), (0, 1, 1, 1), (0, 2, 1, 2)]),
        (["a | b | <", "c | d | e"], [(0, 1, 0, 2)]),
        (["a | b | < | d | <", "^ | x | y | z | w"], [(0, 0, 1, 0), (0, 1, 0, 2), (0, 3, 0, 4)]),
    ],
)
def test_merge_rectangles(lines, boxes):
    g = grid(*lines, "===", *(["x | " + " | ".join(["y"] * (len(lines[0].split("|")) - 1))]))
    assert g.header_merges == boxes


def test_merge_boxes_are_in_row_major_anchor_order():
    g = grid("a | b | <", "^ | c | d", "===", "1 | 2 | 3")
    assert g.header_merges == [(0, 0, 1, 0), (0, 1, 0, 2)]


def test_body_merges_are_separate_from_header():
    g = grid("A | B", "===", "x | y", "^ | z")
    assert g.header_merges == [] and g.body_merges == [(0, 0, 1, 0)]


def test_body_merges_indices_are_relative_to_body():
    g = grid("A | B | C", "===", "p | q | r", "x | y | <", "^ | z | w")
    assert g.header_merges == [] and g.body_merges == [(1, 0, 2, 0), (1, 1, 1, 2)]


@pytest.mark.parametrize(
    "lines,line,msg",
    [
        # L-образная область
        (["a | <", "^ | x", "===", "1 | 2"], 2, "не образует прямоугольник"),
        # пять клеток в рамке 2x3
        (["a | b | c", "===", "x | < | y", "^ | ^ | <"], 4, "не образует прямоугольник"),
        # «<» в первой колонке
        (["< | a", "===", "x | y"], 1, "«<» в первой колонке"),
        # «^» в первой строке шапки
        (["a | ^", "===", "x | y"], 1, "«\\^» в первой строке шапки"),
        # «^» в первой строке тела: слияние шапки с телом
        (["a | b", "===", "^ | y"], 3, "первой строке тела"),
    ],
)
def test_merge_errors(lines, line, msg):
    err(lambda: grid(*lines), msg, line=line)


def test_merge_error_reports_column_of_marker():
    e = err(lambda: grid("ab | ^", "===", "x | y"), "первой строке шапки", line=1)
    assert e.col == 6


def test_resolve_merges_standalone_api():
    from gostwriter.markup.ast import Cell

    section = [[Cell([]), Cell(MERGE_LEFT)], [Cell(MERGE_UP), Cell(MERGE_UP)]]
    assert resolve_merges(section) == [(0, 0, 1, 1)]


# --- widths / align ----------------------------------------------------------------------------------


def test_parse_widths_numbers_star_and_comma():
    assert parse_widths("65 25,5 *", 3, 1) == [65.0, 25.5, None]


@pytest.mark.parametrize(
    "text,ncols,msg",
    [
        ("10 * *", 3, "не более одного «\\*»"),
        ("10 20", 3, "2 значений, а в таблице колонок: 3"),
        ("10 x", 2, "не число"),
        ("10 0", 2, "положительной"),
        ("10 -5", 2, "положительной"),
        ("", 1, "0 значений"),
    ],
)
def test_parse_widths_errors(text, ncols, msg):
    err(lambda: parse_widths(text, ncols, 7, 3), msg, line=7, col=3)


def test_resolve_widths_star_takes_the_rest():
    assert resolve_widths([65.0, 25.0, None, 25.0], 165.0, 1) == [65.0, 25.0, 50.0, 25.0]


def test_resolve_widths_fixed_sum_within_tolerance():
    assert resolve_widths([82.5, 83.0], 165.0, 1) == [82.5, 83.0]  # 165.5 = 165 + 0.5


def test_resolve_widths_overflow_message_has_sum_and_body_width():
    e = err(lambda: resolve_widths([100.0, 100.0], 165.0, 5), "сумма ширин 200 мм больше ширины полосы набора 165 мм", line=5)
    assert "200" in str(e) and "165" in str(e)


def test_resolve_widths_just_over_tolerance():
    err(lambda: resolve_widths([82.5, 83.1], 165.0, 1), "больше ширины полосы")


@pytest.mark.parametrize("widths", [[100.0, 65.0, None], [100.0, 70.0, None]])
def test_resolve_widths_star_must_be_positive(widths):
    err(lambda: resolve_widths(widths, 165.0, 1), "на «\\*» не осталось места")


def test_parse_aligns():
    assert parse_aligns("l c r j", 4, 1) == ["left", "center", "right", "justify"]


@pytest.mark.parametrize("text,ncols,msg", [("l x", 2, "допустимы l, c, r, j"), ("l c", 3, "2 значений")])
def test_parse_aligns_errors(text, ncols, msg):
    err(lambda: parse_aligns(text, ncols, 2, 4), msg, line=2, col=4)


# --- <table> целиком ---------------------------------------------------------------------------------


TABLE = """<table id=tab:a n=3 title="Название **нет**" widths="* 20" align="l r" continuation="Продолжение"
       unit="в %" no-bottom-border no-inner-h split-after=1 repeat=1 spacer=no>
A | B
===
1 | 2
</table>"""


def test_table_attribute_map():
    err(lambda: parse(TABLE), "не допускается в заголовках", line=1)
    node = table(TABLE.replace(" **нет**", ""))
    assert (node.id, node.n, node.no_number) == ("tab:a", "3", False)
    assert txt(node.title) == "Название"
    assert node.widths == [None, 20.0] and node.aligns == ["left", "right"]
    assert (node.continuation, node.unit) == ("Продолжение", "в %")
    assert node.no_bottom_border and node.no_inner_h
    assert (node.split_after, node.repeat, node.spacer) == (1, 1, False)
    assert node.ncols == 2 and node.line == 1


def test_table_defaults():
    node = table('<table widths="10 10">\nA | B\n===\n1 | 2\n</table>')
    assert (node.id, node.n, node.title, node.aligns, node.spacer, node.notes) == (None, None, None, None, None, [])
    assert not node.no_bottom_border and not node.no_inner_h and node.rows_obj is None


def test_table_n_none():
    node = table('<table n=none widths="10">\nA\n===\n1\n</table>')
    assert node.no_number and node.n is None


def test_table_rows_obj_reference():
    node = table('<table rows=@data widths="10 10">\nA | B\n===\n</table>')
    assert node.rows_obj.name == "data" and node.grid_body == []


def test_table_notes_list_paragraph_and_one_line():
    base = '<table widths="10">\nA\n===\n1\n{notes}\n</table>'
    lst = table(base.replace("{notes}", "<notes>\n- первая\n- вторая\n</notes>"))
    assert [txt(n) for n in lst.notes] == ["первая", "вторая"]
    par = table(base.replace("{notes}", "<notes>\nодин абзац\nна две строки\n</notes>"))
    assert [txt(n) for n in par.notes] == ["один абзац на две строки"]
    one = table(base.replace("{notes}", "<notes>коротко</notes>"))
    assert [txt(n) for n in one.notes] == ["коротко"]
    assert len(lst.grid_body) == 1


@pytest.mark.parametrize(
    "inner,msg,line",
    [
        ("<notes>\n- a", "тег <notes> не закрыт", 5),
        ("<notes>x</notes> хвост", "после </notes> в строке", 5),
        ("<notes>\n- a\n</notes>\n1 | 2", "после </notes> в таблице ничего", 8),
        ("<notes x>\n- a\n</notes>", "ожидался тег <notes>", 5),
    ],
)
def test_table_notes_errors(inner, msg, line):
    text = '<table widths="10">\nA\n===\n1\n' + inner + "\n</table>"
    err(lambda: parse(text), msg, line=line)


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ('<table>\nA\n===\n1\n</table>', "обязателен атрибут «widths»", 1),
        ('<table widths="10 20">\nA\n===\n1\n</table>', "2 значений, а в таблице колонок: 1", 1),
        ('<table widths="10" align="l c">\nA\n===\n1\n</table>', "align: 2 значений", 1),
        ('<table widths="10" colour=red>\nA\n===\n1\n</table>', "неизвестный атрибут «colour»", 1),
        ('<table widths="10">\nA\n===\n1\n', "тег <table> не закрыт", 1),
        ('<table widths="10">\nA\n1\n</table>', "нет разделителя", 1),
        ('<table widths="10">\nA\n===\n1\n===\n2\n</table>', "ровно один", 5),
        ('<table widths="10">\nA | B\n===\n1\n</table>', "в строке 1 колонок, ожидалось 2", 4),
        ('<table widths="10" rows=data>\nA\n===\n</table>', "ссылка на объект", 1),
        ('<table widths="10" id=bad/id>\nA\n===\n1\n</table>', "некорректный id", 1),
        ('<table widths="10">\n<notes>\n- a\n</notes>\n</table>', "таблица пуста", 1),
    ],
)
def test_table_errors(text, msg, line):
    err(lambda: parse(text), msg, line=line)


def test_table_after_paragraph_without_blank_line_and_followed_by_text():
    nodes = parse('текст\n<table widths="10">\nA\n===\n1\n</table>\n<p>после</p>')
    assert [type(n).__name__ for n in nodes] == ["Paragraph", "Table", "Paragraph"]


# --- <figure> ----------------------------------------------------------------------------------------


def test_figure_one_line():
    (node,) = parse("<figure id=fig:a n=2 src=img/c.png width=120>Подпись **рисунка**</figure>")
    assert isinstance(node, Figure)
    assert (node.id, node.n, node.src, node.width_mm) == ("fig:a", "2", "img/c.png", 120.0)
    assert txt(node.caption) == "Подпись рисунка" and node.legend is None and node.note is None


def test_figure_object_source():
    (node,) = parse("<figure src=@chart>Подпись</figure>")
    assert node.src.name == "chart"


def test_figure_with_legend_and_note_children():
    (node,) = parse(
        "<figure src=a.png>\nПодпись\nна две строки\n<legend>\nЛегенда:\nтекст\n</legend>\n<note>\nПримечание\n</note>\n</figure>"
    )
    assert txt(node.caption) == "Подпись на две строки"
    assert txt(node.legend) == "Легенда: текст" and txt(node.note) == "Примечание"


def test_figure_n_none():
    (node,) = parse("<figure src=a.png n=none>x</figure>")
    assert node.no_number


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ("<figure>x</figure>", "обязателен атрибут «src»", 1),
        ("<figure src=a.png></figure>", "нет подписи", 1),
        ("<figure src=a.png>\n<legend>x</legend>\n</figure>", "нет подписи", 1),
        ("<figure src=a.png>\nП\n<legend>a</legend>\n<legend>b</legend>\n</figure>", "указан дважды", 4),
        ("<figure src=a.png>\nП\n<legend>\na\n</figure>", "тег <legend> не закрыт", 3),
        ("<figure src=a.png>\nП\n<legend>a\n</legend>\n</figure>", "должен быть на своей строке", 3),
        ("<figure src=a.png>\nП\n<note>a</note> хвост\n</figure>", "после </note>", 3),
        ("<figure src=a.png width=wide>x</figure>", "ожидалось число", 1),
        ("<figure src=a.png>x <fn>y</fn></figure>", "<fn> разрешена только в абзацах", 1),
        ("<figure src=a.png>\nП\n<legend>\nа\n\nб\n</legend>\n</figure>", "пустая строка внутри <legend>", 5),
    ],
)
def test_figure_errors(text, msg, line):
    err(lambda: parse(text), msg, line=line)
