"""GWML, фаза 1: строчная разметка (inline) — токенизатор, стек, контексты full/rich/plain."""

from __future__ import annotations

import pytest

from gostwriter.markup import MarkupError
from gostwriter.markup.ast import Dash, Footnote, Ref, Styled, Text
from gostwriter.markup.inline import Joined, parse_inline


def ser(nodes) -> str:
    """Компактная запись дерева: текст как есть, Styled -> [тег:содержимое]."""
    out = []
    for n in nodes:
        if isinstance(n, Text):
            out.append(n.text)
        elif isinstance(n, Dash):
            out.append(f"<--:{n.kind}>")
        elif isinstance(n, Ref):
            out.append(f"<ref:{n.target}>")
        elif isinstance(n, Footnote):
            out.append(f"<fn:{ser(n.children)}>")
        else:
            assert isinstance(n, Styled)
            tags = []
            if n.bold:
                tags.append("b")
            if n.italic:
                tags.append("i")
            if n.sup:
                tags.append("sup")
            if n.sub:
                tags.append("sub")
            if n.style:
                tags.append(n.style)
            for name in ("underline", "caps", "font_name", "size_pt"):
                if getattr(n, name) is not None:
                    tags.append(f"{name}={getattr(n, name)}")
            out.append(f"[{','.join(tags)}:{ser(n.children)}]")
    return "".join(out)


def p(text, ctx="full"):
    return ser(parse_inline(text, ctx))


# --- валидные конструкции ----------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,expected",
    [
        ("просто текст", "просто текст"),
        ("a **b** c", "a [b:b] c"),
        ("a *b* c", "a [i:b] c"),
        ("***x***", "[i:[b:x]]"),
        ("**a *b* c**", "[b:a [i:b] c]"),
        ("*a **b** c*", "[i:a [b:b] c]"),
        ("2 * 3 * 4", "2 * 3 * 4"),            # звёздочки между пробелами — литералы
        ("a *b", "a *b"),                       # непарный * — литерал
        ("**a *b", "**a *b"),
        ("**a *b**", "[b:a *b]"),               # непарный * внутри пары не мешает
        ("****", "****"),
        ("\\*lit\\*", "*lit*"),
        ("`a*b**c`", "[inline_code:a*b**c]"),   # внутри кавычек разбора нет
        ("`<sup>`", "[inline_code:<sup>]"),
        ("a < b и c<5 и 3 <4", "a < b и c<5 и 3 <4"),
        ("x<sup>2</sup>", "x[sup:2]"),
        ("H<sub>2</sub>O", "H[sub:2]O"),
        ("<term>термин</term>", "[term_bold:термин]"),
        ("<sp>Р а з</sp>", "[letter_spaced:Р а з]"),
        ("<span style=small size=12 font=Arial bold underline=yes caps>x</span>",
         "[b,small,underline=True,caps=True,font_name=Arial,size_pt=12.0:x]"),
        ("<span italic=no>x</span>", "[:x]"),
        ("<sup>a **b**</sup>", "[sup:a [b:b]]"),
        ("**a <sup>2</sup>**", "[b:a [sup:2]]"),
        ("a <ref tab:kpi/> b", "a <ref:tab:kpi> b"),
        ("<ref fig:1.2-a/>", "<ref:fig:1.2-a>"),
        ("a -- b 1--5", "a <--:em> b 1<--:range>5"),
        ("a > b", "a > b"),
        ("{фигурные} скобки", "{фигурные} скобки"),
    ],
)
def test_inline_valid(text, expected):
    assert p(text) == expected


@pytest.mark.parametrize("ch", list("\\*`<>|^-@{}"))
def test_inline_every_escape(ch):
    assert p("a\\" + ch + "b") == f"a{ch}b"


def test_inline_escaped_tag_start_is_text():
    assert p("\\<sup>x") == "<sup>x"


def test_inline_empty_text():
    assert parse_inline("") == []


def test_inline_adjacent_text_is_merged():
    nodes = parse_inline("a\\*b\\*c")
    assert len(nodes) == 1 and nodes[0].text == "a*b*c"


def test_inline_fn_in_full_context():
    nodes = parse_inline("Текст<fn>Сноска. <ref x/></fn> дальше", "full")
    assert ser(nodes) == "Текст<fn:Сноска. <ref:x>> дальше"
    assert isinstance(nodes[1], Footnote)


def test_inline_span_attributes_types():
    (node,) = parse_inline("<span size=11,5 font='Fira Code' caps=no>x</span>")
    assert node.size_pt == 11.5 and node.font_name == "Fira Code" and node.caps is False


# --- позиции и ошибки --------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,ctx,col,msg",
    [
        ("**a *b** c*", "full", 7, "пересечение"),
        ("**a <sup>b** c</sup>", "full", 11, "закрывается внутри незакрытого <sup>"),
        ("a `b", "full", 3, "не закрыт обратный апостроф"),
        ("a `` b", "full", 3, "пустой фрагмент кода"),
        ("x <tabel> y", "full", 3, "неизвестный тег <tabel>"),
        ("x <b>bold</b>", "full", 3, "неизвестный тег <b>"),
        ("см. <table> ниже", "full", 5, "тег <table> должен начинаться с новой строки"),
        ("см. <p>x</p>", "full", 5, "тег <p> должен начинаться с новой строки"),
        ("x </p>", "full", 3, "закрывающий тег </p> без открывающего"),
        ("x <sup>2", "full", 3, "тег <sup> не закрыт"),
        ("x </sup>", "full", 3, "без открывающего"),
        ("<sup><sub>x</sup></sub>", "full", 12, "пересечение тегов"),
        ("<sup/>", "full", 1, "не может быть самозакрывающимся"),
        ("<sup x=1>a</sup>", "full", 6, "неизвестный атрибут"),
        ("<ref/>", "full", 1, "не указан id"),
        ("<ref a>", "full", 1, "самозакрывающимся"),
        ("<ref a b/>", "full", 8, "неизвестный атрибут"),
        ("<ref bad id/>", "full", 10, "неизвестный атрибут"),
        ("<ref a/b/>", "full", 1, "некорректный id"),
        ("a <sup", "full", 3, "незакрытый или некорректный тег"),
        ("a <sup x=\"y>b", "full", 3, "незакрытый или некорректный тег"),
        ("</ >", "full", 1, "некорректный тег"),
        ("a \\q", "full", 3, "недопустимое экранирование"),
        ("конец \\", "full", 7, "в конце текста"),
        ("<span bold=perhaps>x</span>", "full", 12, "yes/no"),
        ("</sup x>", "full", 1, "не должно быть атрибутов"),
    ],
)
def test_inline_errors(text, ctx, col, msg):
    with pytest.raises(MarkupError, match=msg) as ei:
        parse_inline(text, ctx, line=7)
    assert ei.value.line == 7
    assert ei.value.col == col


def test_inline_error_position_in_joined_multiline():
    src = Joined([(4, 1, "первая строка"), (5, 3, "вторая **ошибка *тут** x*")])
    with pytest.raises(MarkupError) as ei:
        parse_inline(src)
    assert ei.value.line == 5


def test_inline_unclosed_tag_reports_opening_position():
    src = Joined([(2, 1, "a"), (3, 1, "b <sup>c")])
    with pytest.raises(MarkupError, match="не закрыт") as ei:
        parse_inline(src)
    assert (ei.value.line, ei.value.col) == (3, 3)


# --- контексты ---------------------------------------------------------------------------------------


@pytest.mark.parametrize(
    "text,msg",
    [
        ("a <fn>x</fn>", "<fn> разрешена только в абзацах"),
    ],
)
def test_fn_forbidden_in_rich(text, msg):
    with pytest.raises(MarkupError, match=msg):
        parse_inline(text, "rich")


@pytest.mark.parametrize(
    "text",
    ["**x**", "*x*", "`x`", "x<sup>2</sup>", "<term>t</term>", "<span bold>x</span>", "a <fn>x</fn>"],
)
def test_plain_context_forbids_markup(text):
    with pytest.raises(MarkupError, match="не допускается в заголовках"):
        parse_inline(text, "plain")


def test_plain_context_allows_text_escapes_ref_and_literal_star():
    assert p("Раздел \\*1\\* <ref sec:a/> 2 * 3 a *b", "plain") == "Раздел *1* <ref:sec:a> 2 * 3 a *b"


@pytest.mark.parametrize("text", ["**x**", "`x`", "<sup>2</sup>", "<fn>x</fn>"])
def test_fn_body_is_flat_text(text):
    with pytest.raises(MarkupError, match="не допускается внутри <fn>|не допускается"):
        parse_inline(f"a <fn>{text}</fn>", "full")


def test_fn_allows_literal_star():
    assert p("a <fn>5 * 3</fn>") == "a <fn:5 * 3>"
