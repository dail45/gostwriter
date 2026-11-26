"""GWML, фаза 1: блочный парсер — абзацы, заголовки, списки, теги и все ошибки §4."""

from __future__ import annotations

import pytest

from gostwriter.enums import ListKind
from gostwriter.markup import MarkupError, parse
from gostwriter.markup.ast import (
    UNSET,
    Code,
    Example,
    Heading,
    ListBlock,
    Note,
    PageBreak,
    Paragraph,
    Point,
    Styled,
    Toc,
)


def txt(inlines) -> str:
    """Плоский текст inline-узлов (Styled — содержимое без пометок)."""
    out = []
    for n in inlines:
        out.append(txt(n.children) if hasattr(n, "children") else getattr(n, "text", "<?>"))
    return "".join(out)


def one(text):
    nodes = parse(text)
    assert len(nodes) == 1, nodes
    return nodes[0]


def fails(text, msg, *, line=None, col=None):
    with pytest.raises(MarkupError, match=msg) as ei:
        parse(text)
    if line is not None:
        assert ei.value.line == line
    if col is not None:
        assert ei.value.col == col
    return ei.value


# --- абзацы ------------------------------------------------------------------------------------------


def test_paragraph_lines_are_joined_with_space():
    node = one("первая строка\n  вторая строка\nтретья")
    assert isinstance(node, Paragraph) and txt(node.content) == "первая строка вторая строка третья"
    assert node.style is None and node.align is None


def test_blank_line_separates_paragraphs():
    nodes = parse("a\n\n\nb")
    assert [txt(n.content) for n in nodes] == ["a", "b"]
    assert [n.line for n in nodes] == [1, 4]


def test_paragraph_with_inline_markup():
    node = one("текст **жирный** и x<sup>2</sup>")
    assert any(isinstance(c, Styled) and c.bold for c in node.content)
    assert any(isinstance(c, Styled) and c.sup for c in node.content)


def test_paragraph_starting_with_inline_tag_is_not_block_tag():
    node = one("<sup>2</sup> степень")
    assert isinstance(node, Paragraph) and isinstance(node.content[0], Styled)


def test_hash_without_space_is_paragraph():
    assert isinstance(one("#хештег"), Paragraph)


# --- заголовки ---------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,level,numbered,in_toc,title",
    [
        ("# Раздел", 1, True, True, "Раздел"),
        ("### Пункт", 3, True, True, "Пункт"),
        ("######### Девятый", 9, True, True, "Девятый"),
        ("# ВВЕДЕНИЕ {unnumbered}", 1, False, True, "ВВЕДЕНИЕ"),
        ("# РЕФЕРАТ {no-toc}", 1, False, False, "РЕФЕРАТ"),
        ("## Х {unnumbered no-toc}", 2, False, False, "Х"),
        ("# Множество \\{a\\}", 1, True, True, "Множество {a}"),
        ("#   Лишние   пробелы   ", 1, True, True, "Лишние   пробелы"),
    ],
)
def test_heading(text, level, numbered, in_toc, title):
    node = one(text)
    assert isinstance(node, Heading)
    assert (node.level, node.numbered, node.in_toc, txt(node.title)) == (level, numbered, in_toc, title)


def test_heading_followed_directly_by_text():
    nodes = parse("# A\nтекст")
    assert [type(n).__name__ for n in nodes] == ["Heading", "Paragraph"]


def test_heading_interrupts_paragraph():
    assert [type(n).__name__ for n in parse("text\n## H")] == ["Paragraph", "Heading"]


@pytest.mark.parametrize(
    "text,msg,col",
    [
        ("# A {bogus}", "неизвестный флаг заголовка «bogus»", 6),
        ("# A {unnumbered, no-toc}", "неизвестный флаг", 6),
        ("# A {}", "пустые флаги", 6),
        ("########## Десять", "не может быть больше 9", 1),
        ("# ", "пустой заголовок", 1),
        ("# **жирный**", "не допускается в заголовках", 3),
    ],
)
def test_heading_errors(text, msg, col):
    fails(text, msg, line=1, col=col)


# --- списки ------------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,kind",
    [
        ("- а\n- б", ListKind.DASH),
        ("а) один\nб) два", ListKind.LETTER),
        ("a) one\nb) two", ListKind.LETTER),
        ("1) один\n2) два", ListKind.DIGIT),
        ("10) десять\n11) одиннадцать", ListKind.DIGIT),
    ],
)
def test_list_kinds(text, kind):
    node = one(text)
    assert isinstance(node, ListBlock) and node.kind is kind and len(node.items) == 2
    assert not node.bibliography


def test_list_item_continuation_is_joined():
    node = one("- длинный\n  пункт\n  списка\n- второй")
    assert [txt(i.content) for i in node.items] == ["длинный пункт списка", "второй"]


def test_list_nesting_and_mixed_kinds():
    node = one("- а\n  1) б\n  2) в\n    а) г\n- д")
    (a, d) = node.items
    assert a.kind is ListKind.DASH and txt(d.content) == "д"
    assert [c.kind for c in a.children] == [ListKind.DIGIT, ListKind.DIGIT]
    assert a.children[1].children[0].kind is ListKind.LETTER
    assert node.items[1].children == []


def test_list_numbering_markers_are_ignored():
    node = one("1) a\n5) b\n9) c")
    assert [txt(i.content) for i in node.items] == ["a", "b", "c"]


def test_marker_inside_paragraph_is_plain_text():
    node = one("Текст\n1) не пункт\n- и это тоже")
    assert isinstance(node, Paragraph) and txt(node.content) == "Текст 1) не пункт - и это тоже"


def test_blank_line_splits_lists():
    nodes = parse("- a\n\n- b")
    assert [type(n).__name__ for n in nodes] == ["ListBlock", "ListBlock"]


def test_double_dash_is_not_a_marker():
    assert isinstance(one("-- не пункт"), Paragraph)


def test_uppercase_letter_is_not_a_marker():
    assert isinstance(one("А) не пункт"), Paragraph)


def test_list_item_line_numbers():
    node = one("- a\n- b\n  c")
    assert [i.line for i in node.items] == [1, 2]


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ("- a\n1) b", "смешаны виды маркеров", 2),
        ("- a\n- ", "пустой пункт списка", 2),
        ("- a\n -b", "без маркера", 2),
        ("- a\n - b", "не менее 2 пробелов", 2),
        ("- a\n    - b\n  - c", "непоследовательный отступ", 3),
        ("- a\nпродолжение без отступа", "без маркера должна иметь отступ", 2),
        ("- a <fn>x</fn>", "<fn> разрешена только в абзацах", 1),
    ],
)
def test_list_errors(text, msg, line):
    fails(text, msg, line=line)


def test_unpaired_star_in_list_item_is_literal():
    assert txt(one("- a **b").items[0].content) == "a **b"


# --- <p> и <point> -----------------------------------------------------------------------------------


def test_p_one_line_with_attributes():
    node = one("<p style=small_text align=center>Источник: журнал.</p>")
    assert isinstance(node, Paragraph)
    assert (node.style, node.align, txt(node.content)) == ("small_text", "center", "Источник: журнал.")


def test_p_multiline_body_is_joined():
    node = one("<p>\nстрока один\n  строка два\n</p>")
    assert txt(node.content) == "строка один строка два" and node.line == 1


def test_p_multiline_attributes():
    node = one("<p\n  style=x\n  align=right\n>\nтекст\n</p>")
    assert (node.style, node.align, txt(node.content)) == ("x", "right", "текст")


def test_p_attribute_value_may_contain_gt_in_quotes():
    node = one('<p style="a>b">x</p>')
    assert node.style == "a>b"


def test_p_inline_markup_inside():
    node = one("<p>**жирный** текст</p>")
    assert node.content[0].bold is True


def test_point():
    node = one("<point>Текст пункта</point>")
    assert isinstance(node, Point) and txt(node.content) == "Текст пункта"


def test_point_multiline():
    assert txt(one("<point>\nа\nб\n</point>").content) == "а б"


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ("<p align=middle>x</p>", "допустимы значения", 1),
        ("<p colour=red>x</p>", "неизвестный атрибут «colour»", 1),
        ("<p>\nа\n\nб\n</p>", "пустая строка внутри <p>", 3),
        ("<p></p>", "пуст", 1),
        ("<p>\n</p>", "пуст", 1),
        ("<p>\ntext", "не закрыт", 1),
        ("<p>text", "должен быть на своей строке", 1),
        ("<p>x</p> хвост", "после </p>", 1),
        ("<p>\nx\n</p> хвост", "после </p>", 3),
        ("<p/>", "не может быть самозакрывающимся", 1),
        ("</p>", "закрывающий тег </p> без открывающего", 1),
        ("<p style=x", "не завершён", 1),
        ("<point foo>x</point>", "неизвестный атрибут", 1),
        ("<p>a **b** <fn>c</fn> <table></p>", "должен начинаться с новой строки", 1),
    ],
)
def test_p_errors(text, msg, line):
    fails(text, msg, line=line)


# --- <sources> ---------------------------------------------------------------------------------------


def test_sources():
    node = one("<sources>\n- Иванов И. И. Книга.\n- Петров П. П. Статья.\n</sources>")
    assert isinstance(node, ListBlock) and node.bibliography and node.kind is ListKind.BIBLIOGRAPHY
    assert [txt(i.content) for i in node.items] == ["Иванов И. И. Книга.", "Петров П. П. Статья."]
    assert all(i.kind is ListKind.BIBLIOGRAPHY for i in node.items)


def test_sources_continuation_indented_body_and_blank_lines():
    node = one("<sources>\n  - a\n    продолжение\n\n  - b\n</sources>")
    assert [txt(i.content) for i in node.items] == ["a продолжение", "b"]


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ("<sources>\n1) a\n</sources>", "допустимы только пункты «- …»", 2),
        ("<sources>\n- a\n  - b\n</sources>", "вложенные пункты здесь не допускаются", 3),
        ("<sources>\n</sources>", "<sources> пуст", 1),
        ("<sources>\nпросто текст\n</sources>", "ожидался пункт списка", 2),
        ("<sources>\n- a", "не закрыт", 1),
    ],
)
def test_sources_errors(text, msg, line):
    fails(text, msg, line=line)


# --- <note> / <example> ------------------------------------------------------------------------------


def test_note_single_paragraph():
    node = one("<note>\nТекст\nпримечания\n</note>")
    assert isinstance(node, Note) and not node.plural
    assert [txt(i) for i in node.items] == ["Текст примечания"]


def test_note_one_line():
    assert [txt(i) for i in one("<note>Кратко</note>").items] == ["Кратко"]


def test_note_list_is_plural():
    node = one("<note>\n- первое\n- второе\n</note>")
    assert node.plural and [txt(i) for i in node.items] == ["первое", "второе"]


def test_example_single_and_list():
    single = one("<example>Пример</example>")
    plural = one("<example>\n- а\n- б\n</example>")
    assert isinstance(single, Example) and not single.plural
    assert isinstance(plural, Example) and plural.plural and len(plural.items) == 2


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ("<note>\nА\n\nБ\n</note>", "допустим один абзац или список", 3),
        ("<note>\n</note>", "пуст", 1),
        ("<note>\n- a\n  - b\n</note>", "вложенные пункты", 3),
        ("<note>\n1) a\n</note>", "допустимы только пункты «- …»", 2),
        ("<example>\n- a\nтекст\n</example>", "без маркера", 3),
        ("<note>a <fn>x</fn></note>", "<fn> разрешена только в абзацах", 1),
    ],
)
def test_note_errors(text, msg, line):
    fails(text, msg, line=line)


# --- <code> ------------------------------------------------------------------------------------------


def test_code_is_raw_and_keeps_blank_lines():
    node = one("<code>\ndef f():\n    return 1\n\nx = 2\n</code>")
    assert isinstance(node, Code) and node.caption is None
    assert node.lines == ["def f():", "    return 1", "", "x = 2"]


def test_code_keeps_relative_indent_after_dedent():
    assert one("<code>\n    a\n      b\n</code>").lines == ["a", "  b"]


def test_code_content_is_not_parsed():
    body = ["<b>**x**", "# h", "- l", "<table>", "a < b"]
    node = one("<code>\n" + "\n".join(body) + "\n</code>")
    assert node.lines == body


def test_code_tabs_are_kept():
    assert one("<code>\n\ta\n\t\tb\n</code>").lines == ["a", "\tb"]


def test_code_trims_leading_and_trailing_blank_lines():
    assert one("<code>\n\nx\n\n</code>").lines == ["x"]


def test_code_caption_and_one_line():
    node = one('<code caption="Листинг 1">x = 1</code>')
    assert txt(node.caption) == "Листинг 1" and node.lines == ["x = 1"]


def test_code_followed_by_paragraph_without_blank_line():
    assert [type(n).__name__ for n in parse("<code>\nx\n</code>\nтекст")] == ["Code", "Paragraph"]


@pytest.mark.parametrize(
    "text,msg,line",
    [
        ("<code>\n</code>", "листинг <code> пуст", 1),
        ('<code caption="**x**">\ny\n</code>', "не допускается в заголовках", 1),
        ("<code>\nx", "не закрыт", 1),
        ("<code lang=py>\nx\n</code>", "неизвестный атрибут «lang»", 1),
    ],
)
def test_code_errors(text, msg, line):
    fails(text, msg, line=line)


# --- <toc/>, <pagebreak/> ----------------------------------------------------------------------------


def test_toc_defaults_and_attributes():
    node = one("<toc/>")
    assert isinstance(node, Toc) and node.heading is UNSET and node.levels is None and node.placeholder is None
    node = one("<toc levels=1-3 heading=none/>")
    assert node.levels == "1-3" and node.heading is None
    node = one('<toc heading="Оглавление" placeholder="F9"/>')
    assert node.heading == "Оглавление" and node.placeholder == "F9"


def test_pagebreak():
    assert isinstance(one("<pagebreak/>"), PageBreak)


@pytest.mark.parametrize(
    "text,msg",
    [
        ("<toc levels=3/>", "ожидался диапазон"),
        ("<toc levels=3-1/>", "ожидался диапазон"),
        ("<toc>", "должен быть самозакрывающимся"),
        ("<toc/> хвост", "после <toc/>"),
        ("<toc x=1/>", "неизвестный атрибут"),
        ("<pagebreak></pagebreak>", "должен быть самозакрывающимся"),
    ],
)
def test_toc_pagebreak_errors(text, msg):
    fails(text, msg, line=1)


# --- общие правила тегов -----------------------------------------------------------------------------


@pytest.mark.parametrize(
    "name",
    ["formula", "where", "appendix", "callout", "call", "include",
     "title-page", "executors", "abstract", "terms", "abbreviations"],
)
def test_later_phase_tags_are_recognised_but_unsupported(name):
    fails(f"<{name}/>", f"тег <{name}> пока не поддерживается", line=1, col=1)


@pytest.mark.parametrize("child,parent", [("notes", "table"), ("legend", "figure")])
def test_child_tags_are_only_valid_inside_parent(child, parent):
    fails(f"<{child}>x</{child}>", f"тег <{child}> допустим только внутри <{parent}>", line=1, col=1)


def test_unknown_block_level_tag_is_unknown_tag_error():
    fails("<tabel id=1>\nx\n</tabel>", "неизвестный тег <tabel>", line=1, col=1)


def test_block_tag_in_the_middle_of_a_line_is_error():
    fails("текст <table> ещё", "тег <table> должен начинаться с новой строки", line=1, col=7)


def test_unclosed_tag_reports_opening_line():
    fails("x\n\n<note>\nтекст", "тег <note> не закрыт", line=3)


def test_block_tag_interrupts_paragraph():
    nodes = parse("текст\n<pagebreak/>\nещё")
    assert [type(n).__name__ for n in nodes] == ["Paragraph", "PageBreak", "Paragraph"]


def test_mixed_document_order_and_line_numbers():
    src = "\n# Раздел\n\nТекст.\n\n- а\n- б\n\n<pagebreak/>\n"
    nodes = parse(src)
    assert [type(n).__name__ for n in nodes] == ["Heading", "Paragraph", "ListBlock", "PageBreak"]
    assert [n.line for n in nodes] == [2, 4, 6, 9]


def test_closing_tag_must_start_at_column_zero():
    # отступленный </note> закрывающим не считается -> тег не закрыт
    fails("<note>\nтекст\n  </note>", "не закрыт", line=1)
