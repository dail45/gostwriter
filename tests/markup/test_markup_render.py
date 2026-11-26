"""GWML, фаза 1: рендер (doc.write) — элементы фазы 1 и совпадение XML с ручными вызовами add_*."""

from __future__ import annotations

import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH

from gostwriter import ListItem, Span, create_document, presets
from gostwriter.enums import ListKind
from gostwriter.markup import MarkupError
from gostwriter.markup import write as markup_write
from tests.golden.normalize import extract_parts


def make_cfg():
    cfg = presets.gost_732_2017()
    cfg.styles.derive(
        "normal",
        "small_text",
        name="Текст мелкий",
        style_id="GostSmallText",
        run={"size_pt": 12},
        para={"line_spacing": 1.0, "first_line_cm": 0.0, "space_before_pt": 2.0},
    )
    return cfg


def new_doc():
    return create_document(make_cfg())


def parts(doc, tmp_path, name="doc"):
    out = tmp_path / f"{name}.docx"
    doc.save(out)
    return extract_parts(out.read_bytes())


def style_name(doc, key):
    return doc.config.styles.paragraph[key].name


def find(doc, prefix):
    hits = [p for p in doc.raw_doc.paragraphs if p.text.startswith(prefix)]
    assert hits, f"нет абзаца, начинающегося с {prefix!r}: {[p.text for p in doc.raw_doc.paragraphs]}"
    return hits[0]


ALL_PHASE1 = """
    # ВВЕДЕНИЕ {unnumbered}

    # РЕФЕРАТ {no-toc}

    Обычный абзац **жирный** и x<sup>2</sup>.
    Вторая строка.

    ## Раздел

    <point>Пункт текста</point>

    - один
    - два

    а) а-один
    б) а-два

    <p style=small_text align=center>Мелкий</p>

    <sources>
    - Источник А
    - Источник Б
    </sources>

    <note>Кратко</note>
    <example>Пример</example>

    <code caption="Листинг 1">
    x = 1

    y = 2
    </code>

    <pagebreak/>
    <toc/>
"""


# --- рендер всех элементов фазы 1 --------------------------------------------------------------------


def test_all_phase1_elements_are_rendered():
    doc = new_doc()
    doc.write(ALL_PHASE1)
    cfg = doc.config
    paras = doc.raw_doc.paragraphs

    h = find(doc, "ВВЕДЕНИЕ")
    assert h.style.name == style_name(doc, cfg.elements.headings.unnumbered)
    assert find(doc, "РЕФЕРАТ").style.name == style_name(doc, cfg.elements.headings.no_toc)
    assert find(doc, "Раздел").style.name == style_name(doc, cfg.elements.headings.levels[1])

    body = find(doc, "Обычный абзац")
    assert body.text == "Обычный абзац жирный и x2. Вторая строка."
    runs = {r.text: r for r in body.runs}
    assert runs["жирный"].bold is True and runs["2"].font.superscript is True

    assert find(doc, "Пункт текста").style.name == style_name(doc, cfg.elements.headings.point)

    dash = [p for p in paras if p.style.name == style_name(doc, cfg.elements.lists.kind(ListKind.DASH).style)]
    assert [p.text[:3] for p in dash] == ["оди", "два"]
    letters = [p for p in paras if p.style.name == style_name(doc, cfg.elements.lists.kind(ListKind.LETTER).style)]
    assert [p.text[:5] for p in letters] == ["а-оди", "а-два"]

    small = find(doc, "Мелкий")
    assert small.style.name == "Текст мелкий" and small.alignment == WD_ALIGN_PARAGRAPH.CENTER

    bib = [p for p in paras if p.style.name == style_name(doc, cfg.elements.lists.bibliography.style)]
    assert [p.text for p in bib] == ["Источник А", "Источник Б"]

    assert "Кратко" in find(doc, "Примечание").text
    assert find(doc, "Пример").text.endswith("Пример")

    code_style = style_name(doc, cfg.elements.code.style)
    code = [p for p in paras if p.style.name == code_style]
    assert [p.text for p in code][0] == "x = 1" and [p.text for p in code][-1] == "y = 2" and len(code) == 3
    assert find(doc, "Листинг 1")

    xml = doc.raw_doc.element.xml
    assert 'w:type="page"' in xml
    assert "TOC" in xml


def test_nested_and_mixed_lists_render():
    doc = new_doc()
    doc.write("- корень\n  1) один\n  2) два\n- второй")
    assert len(doc.raw_doc.paragraphs) == 4
    # вложенность: ilvl второго и третьего абзаца = 1
    levels = [p._p.pPr.numPr.ilvl.val for p in doc.raw_doc.paragraphs]
    assert levels == [0, 1, 1, 0]


def test_note_with_leading_text_and_markup_is_single_note():
    doc = new_doc()
    doc.write("<note>Смотри **тут**</note>")
    texts = [p.text for p in doc.raw_doc.paragraphs]
    assert len(texts) == 1 and texts[0].endswith("Смотри тут") and "Примечания" not in texts[0]


def test_plural_note_and_example_list():
    doc = new_doc()
    doc.write("<note>\n- а\n- б\n</note>\n<example>\n- в\n- г\n</example>")
    texts = [p.text for p in doc.raw_doc.paragraphs]
    assert texts[0].startswith("Примечания") and len(texts) == 6


def test_toc_attributes():
    doc = new_doc()
    doc.write('<toc levels=1-2 heading="Оглавление" placeholder="F9"/>')
    xml = doc.raw_doc.element.xml
    assert '1-2' in xml and any(p.text == "Оглавление" for p in doc.raw_doc.paragraphs)


def test_toc_heading_none_has_no_heading():
    doc = new_doc()
    doc.write("<toc heading=none/>")
    assert not any(p.text == doc.config.elements.toc.heading for p in doc.raw_doc.paragraphs)


def test_successive_writes_append():
    doc = new_doc()
    doc.write("первый")
    doc.write("второй", base_dir=".", unused_object=object())
    assert [p.text for p in doc.raw_doc.paragraphs] == ["первый", "второй"]


def test_module_level_write_matches_method():
    a, b = new_doc(), new_doc()
    a.write("# А\n\nтекст")
    markup_write(b, "# А\n\nтекст")
    assert [p.text for p in a.raw_doc.paragraphs] == [p.text for p in b.raw_doc.paragraphs]


def test_markup_argument_is_positional_only():
    with pytest.raises(TypeError):
        new_doc().write(markup="текст")  # type: ignore[call-arg]


# --- ошибки рендера и метка источника ----------------------------------------------------------------


def test_heading_level_beyond_config_is_error():
    cfg = make_cfg()
    cfg.elements.headings.levels = cfg.elements.headings.levels[:3]
    doc = create_document(cfg)
    with pytest.raises(MarkupError, match="уровень заголовка 4 больше допустимого") as ei:
        doc.write("# A\n\n#### Слишком глубоко")
    assert ei.value.line == 3


def test_unnumbered_heading_ignores_level_limit():
    cfg = make_cfg()
    cfg.elements.headings.levels = cfg.elements.headings.levels[:3]
    doc = create_document(cfg)
    doc.write("##### Глубокий {unnumbered}")
    assert doc.raw_doc.paragraphs[0].text == "Глубокий"


def test_parse_error_gets_python_source_label():
    doc = new_doc()
    with pytest.raises(MarkupError) as ei:
        doc.write("<tabel/>")
    text = str(ei.value)
    assert text.startswith("test_markup_render.py:") and "(markup):1:1:" in text and "неизвестный тег <tabel>" in text


def test_module_level_write_error_label():
    with pytest.raises(MarkupError) as ei:
        markup_write(new_doc(), "# A\n\n<table/>")
    assert str(ei.value).startswith("test_markup_render.py:") and ":3:1:" in str(ei.value)


def test_ref_to_unknown_id_is_error_with_position():
    with pytest.raises(MarkupError, match="неизвестный id «tab:a»") as ei:
        new_doc().write("текст <ref tab:a/>")
    assert (ei.value.line, ei.value.col) == (1, 7)


def test_conflicting_character_styles_are_error():
    with pytest.raises(MarkupError, match="два разных символьных стиля"):
        new_doc().write("<term>a <sp>b</sp></term>")


def test_same_character_style_nested_is_fine():
    doc = new_doc()
    doc.write("<term>a <term>b</term></term>")
    assert doc.raw_doc.paragraphs[0].text == "a b"


# --- совпадение XML с ручными add_* ------------------------------------------------------------------


def test_basic_markup_equals_manual_calls(tmp_path):
    marked = new_doc()
    marked.write(
        """
        # Раздел

        Абзац из двух строк
        текста.

        - один
        - два
        """
    )
    manual = new_doc()
    manual.add_heading("Раздел")
    manual.add_text("Абзац из двух строк текста.")
    manual.add_list(["один", "два"], ListKind.DASH)
    assert parts(marked, tmp_path, "marked") == parts(manual, tmp_path, "manual")


def test_all_phase1_markup_equals_manual_calls(tmp_path):
    marked = new_doc()
    marked.write(ALL_PHASE1)

    m = new_doc()
    m.add_heading("ВВЕДЕНИЕ", 1, numbered=False)
    m.add_heading("РЕФЕРАТ", 1, numbered=False, in_toc=False)
    m.add_text(["Обычный абзац ", Span("жирный", bold=True), " и x", Span("2", sup=True), ". Вторая строка."])
    m.add_heading("Раздел", 2)
    m.add_point("Пункт текста")
    m.add_list(["один", "два"], ListKind.DASH)
    m.add_list(["а-один", "а-два"], ListKind.LETTER)
    m.add_text("Мелкий", style="small_text", align="center")
    m.add_bibliography(["Источник А", "Источник Б"])
    m.add_note("Кратко")
    m.add_example("Пример")
    m.add_code_block(["x = 1", "", "y = 2"], caption="Листинг 1")
    m.raw_doc.add_page_break()
    m.add_toc()
    assert parts(marked, tmp_path, "marked") == parts(m, tmp_path, "manual")


def test_nested_list_notes_and_toc_options_equal_manual_calls(tmp_path):
    marked = new_doc()
    marked.write(
        """
        - корень
          1) один
          2) два
        - второй

        <note>Смотри **тут**</note>

        <note>
        - а
        - б
        </note>

        <toc levels=1-2 heading=none/>
        """
    )
    m = new_doc()
    m.add_list([ListItem("корень", ["один", "два"], ListKind.DIGIT), "второй"], ListKind.DASH)
    m.add_note([Span("Смотри "), Span("тут", bold=True)])
    m.add_note(["а", "б"])
    m.add_toc(levels="1-2", heading=None)
    assert parts(marked, tmp_path, "marked") == parts(m, tmp_path, "manual")
