"""GWML, фаза 1: подготовка текста (source), тег-сканер и атрибуты (attrs), MarkupError."""

from __future__ import annotations

import pytest

from gostwriter.markup import MarkupError, parse
from gostwriter.markup.ast import ObjRef
from gostwriter.markup.attrs import locate, parse_attrs, scan_tag
from gostwriter.markup.source import prepare


# --- MarkupError -------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "kwargs,expected",
    [
        (dict(line=14, col=7, source="report.gw"), "report.gw:14:7: msg"),
        (dict(line=3), "<markup>:3: msg"),
        (dict(), "<markup>: msg"),
        (dict(col=5), "<markup>: msg"),
    ],
)
def test_error_format(kwargs, expected):
    assert str(MarkupError("msg", **kwargs)) == expected


def test_error_source_can_be_set_later():
    err = MarkupError("msg", line=1, col=2)
    err.source = "a.py:10 (markup)"
    assert str(err) == "a.py:10 (markup):1:2: msg"


def test_error_is_value_error():
    assert issubclass(MarkupError, ValueError)


# --- prepare() ---------------------------------------------------------------------------------------


def test_prepare_drops_first_empty_line_and_dedents():
    p = prepare("\n    # A\n\n    text\n    ")
    assert p.text.startswith("# A\n\ntext")
    assert p.first_line == 2


def test_prepare_without_leading_empty_line_keeps_first_line_1():
    p = prepare("  a\n  b")
    assert (p.text, p.first_line) == ("a\nb", 1)


def test_prepare_crlf():
    assert prepare("a\r\nb\rc").text == "a\nb\nc"


def test_prepare_tab_in_indent_is_error():
    with pytest.raises(MarkupError, match="табуляция") as ei:
        prepare("a\n\tb")
    assert (ei.value.line, ei.value.col) == (2, 1)


def test_prepare_tab_after_text_is_fine():
    assert prepare("a\tb").text == "a\tb"


def test_prepare_tab_inside_code_is_kept():
    text = "<code>\n\tx = 1\n  \ty = 2\n</code>"
    assert prepare(text).text == text


def test_prepare_tab_after_code_is_error_again():
    with pytest.raises(MarkupError, match="табуляция") as ei:
        prepare("<code>\n\tx\n</code>\n\ttext")
    assert ei.value.line == 4


def test_prepare_rejects_non_string():
    with pytest.raises(MarkupError, match="ожидалась строка"):
        prepare(123)


def test_prepare_rejects_arbitrary_template_like_object():
    class FakeTemplate:
        strings = ("a",)
        interpolations = ()

    with pytest.raises(MarkupError, match="ожидалась строка"):
        prepare(FakeTemplate())


def test_parse_does_not_need_document():
    assert parse("текст")  # только разбор: ни документа, ни конфига


def test_parse_error_gets_source_label():
    with pytest.raises(MarkupError) as ei:
        parse("<tabel>", source="r.gw")
    assert str(ei.value).startswith("r.gw:1")


def test_parse_line_numbers_follow_dropped_first_line():
    with pytest.raises(MarkupError) as ei:
        parse("\ntext\n\n<tabel x/>")
    assert ei.value.line == 4


# --- scan_tag / locate -------------------------------------------------------------------------------


def test_scan_tag_basic():
    tag = scan_tag("<p style=x>text", 0)
    assert (tag.name, tag.closing, tag.self_closing, tag.body, tag.end) == ("p", False, False, " style=x", 11)


def test_scan_tag_self_closing_strips_slash():
    tag = scan_tag("<ref tab:kpi/>", 0)
    assert tag.self_closing and tag.body == " tab:kpi"


def test_scan_tag_closing():
    tag = scan_tag("</sup>x", 0)
    assert tag.closing and tag.name == "sup" and tag.end == 6


def test_scan_tag_gt_inside_quotes():
    tag = scan_tag('<p title="a > b" x>', 0)
    assert tag.body == ' title="a > b" x'


@pytest.mark.parametrize("text", ["<p style=x", '<p title="open>', "< p>", "<1>"])
def test_scan_tag_incomplete_returns_none(text):
    assert scan_tag(text, 0) is None


def test_locate_multiline():
    assert locate("ab\ncd", 1, 5, 3) == (5, 4)
    assert locate("ab\ncd", 4, 5, 3) == (6, 2)


# --- parse_attrs -------------------------------------------------------------------------------------


def _attrs(tag, body, **kw):
    return parse_attrs(tag, body, line=1, col=1, **kw)


def test_attrs_values_quotes_and_bare():
    a = _attrs("p", " style=small_text align='center'")
    assert a.values == {"style": "small_text", "align": "center"}


def test_attrs_flag_and_bool_values():
    a = _attrs("table", " widths=10 no-inner-h spacer=no no-bottom-border=yes")
    assert a.get("no-inner-h") is True and a.get("spacer") is False and a.get("no-bottom-border") is True


def test_attrs_bare_value_may_contain_slash():
    a = _attrs("figure", " src=img/chart.png width=120.5")
    assert a.get("src") == "img/chart.png" and a.get("width") == 120.5


def test_attrs_multiline_body():
    a = _attrs("p", "\n  style=x\n  align=center\n")
    assert a.get("style") == "x" and a.get("align") == "center"


def test_attrs_object_reference_even_when_quoted():
    a = _attrs("call", ' fn=@my_block')
    assert a.get("fn") == ObjRef("my_block", 1, 5)
    assert _attrs("figure", ' src="@chart"').get("src") == ObjRef("chart", 1, 6)


def test_attrs_escaped_at_is_literal():
    assert _attrs("p", r" style=\@x").get("style") == "@x"


def test_attrs_positional_for_ref_and_include():
    assert _attrs("ref", " tab:kpi", inline=True).positional == "tab:kpi"
    assert _attrs("include", " chapters/a.gw").positional == "chapters/a.gw"


@pytest.mark.parametrize(
    "tag,body,col,msg",
    [
        ("p", " colour=red", 2, "неизвестный атрибут «colour»"),
        ("p", " style=a style=b", 10, "указан дважды"),
        ("p", " align=middle", 8, "допустимы значения"),
        ("figure", " src=x width=abc", 14, "ожидалось число"),
        ("table", " widths=1 repeat=1.5", 18, "ожидалось целое"),
        ("table", " widths=1 spacer=maybe", 18, "yes/no"),
        ("table", " id=bad/id widths=1", 5, "некорректный id"),
        ("table", " widths=1 rows=notobj", 16, "ссылка на объект"),
        ("p", " style=@x", 8, "ссылка на объект @имя здесь не допускается"),
        ("p", " style", 2, "требуется значение"),
        ("p", ' style="abc', 8, "не закрыта кавычка"),
        ("p", " style=", 8, "пустое значение"),
        ("p", ' style="a"b', 11, "ожидался пробел"),
        ("p", " =x", 2, "ожидалось имя атрибута"),
        ("call", " fn=@1bad", 5, "некорректное имя объекта"),
    ],
)
def test_attrs_errors_with_column(tag, body, col, msg):
    with pytest.raises(MarkupError, match=msg) as ei:
        _attrs(tag, body)
    assert ei.value.line == 1
    assert ei.value.col == col


def test_attrs_missing_required():
    with pytest.raises(MarkupError, match="обязателен атрибут «widths»"):
        _attrs("table", " id=x")


def test_attrs_unknown_attribute_reports_line_in_multiline_body():
    with pytest.raises(MarkupError) as ei:
        parse_attrs("p", "\n  style=x\n  bogus=1", line=10, col=3)
    assert (ei.value.line, ei.value.col) == (12, 3)
