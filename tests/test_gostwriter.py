"""Комплексные автотесты библиотеки GostWriter (gostwriter), пресетов ВКР / ГОСТ 7.32-2017 и генерации .dotx."""

from __future__ import annotations

import tempfile
import unittest
import zipfile
from pathlib import Path

import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt, RGBColor
from lxml import etree

from gostwriter import (
    AppendixStatus,
    ApprovalBlock,
    CharacterStyle,
    ConversionReport,
    DashStyle,
    ExecutorEntry,
    FootnoteManager,
    ListItem,
    ListKind,
    NestedListIndentMode,
    NirAbstractData,
    NirTitlePageData,
    ParagraphStyle,
    Span,
    StandardPreset,
    SupervisorEntry,
    add_appendix_heading,
    add_bibliography,
    add_dash_list,
    add_digit_list,
    add_example,
    add_executors_list,
    add_explication,
    add_formula,
    add_heading,
    add_letter_list,
    add_list,
    add_nir_abbreviations,
    add_nir_abstract,
    add_nir_terms,
    add_nir_title_page,
    add_note,
    add_table,
    add_text,
    append_table_row,
    build_dotx_template,
    convert_to_preset,
    create_document,
    delete_table_row,
    fill_placeholders,
    find_heading,
    find_paragraph,
    find_paragraphs,
    find_table,
    find_tables,
    gost_appendix_code,
    insert_after,
    insert_at_section_end,
    insert_before,
    insert_list_after,
    insert_list_before,
    insert_table_row,
    insert_text_after,
    insert_text_before,
    omml_run,
    open_document,
    remove_block,
    replace_text,
    set_table_cell,
    update_paragraph,
    validate_appendix_code,
)
from gostwriter.authoring.formulas import _calc_dik_where_tabs_dxa
from gostwriter.config import Basics, presets
from gostwriter.exporters.dotx_writer import WML_DOC_MAIN, WML_TEMPLATE_MAIN
from gostwriter.setup.xml_utils import W_NS


def _qn(local: str) -> str:
    return f"{{{W_NS}}}{local}"


class TestTask0DigitLists(unittest.TestCase):
    """Проверка многоуровневого цифрового перечисления (level=0 и level=1)."""

    def test_multilevel_digit_lists(self) -> None:
        doc = create_document(StandardPreset.VKR_DIK_2018)
        raw = doc.raw_doc

        self.assertIn(ParagraphStyle.LIST_DIGIT.value, [s.name for s in raw.styles])
        self.assertNotIn("Перечисление (влож. цифра)", [s.name for s in raw.styles])

        doc.add_digit_list(["Первый", "Второй"], level=0)
        doc.add_digit_list(["Вложенный 1", "Вложенный 2"], level=1)
        doc.add_digit_list(["Новый список"])

        numbering_el = raw.part.numbering_part.numbering_definitions._numbering
        num_ids = [el.get(_qn("numId")) for el in numbering_el.findall(_qn("num"))]
        self.assertEqual(len(num_ids), len(set(num_ids)), "Обнаружены дублирующиеся numId в numbering.xml")


class TestTask02DashConfig(unittest.TestCase):
    """Проверка Задачи 0.2: конфигурация тире (em/en dash) через Basics пресета (загрузка из TOML: phase 5)."""

    # TOML v2: phase 5 (чтение из TOML вернётся в фазе 5; пока то же значение собирается в коде через Basics)
    def test_default_is_em_dash_and_basics_switching(self) -> None:
        default_cfg = presets.vkr_dik_2018()
        self.assertEqual(default_cfg.basics.dash, DashStyle.EM_DASH)
        self.assertEqual(default_cfg.dash_char, "—")

        cfg = presets.gost_732_2017(Basics(dash=DashStyle.EN_DASH))
        self.assertEqual(cfg.basics.dash, DashStyle.EN_DASH)
        self.assertEqual(cfg.dash_char, "–")
        self.assertEqual(cfg.name, StandardPreset.GOST_732_2017)

    def test_dash_propagates_to_bullets_notes_tables_and_explication(self) -> None:
        for dash_style, expected_char in ((DashStyle.EM_DASH, "\u2014"), (DashStyle.EN_DASH, "\u2013")):
            doc = create_document(presets.vkr_dik_2018(Basics(dash=dash_style)))
            add_note(doc, "Проверка примечания.")
            add_example(doc, "Проверка примера.")
            add_table(doc, [["A"]], [["1"]], [50], caption_num="1", caption_title="Заголовок")
            add_formula(doc, omml_run("x"), number_str="1", explication=[("x", "величина")])

            numbering_el = doc.raw_doc.part.numbering_part.numbering_definitions._numbering
            bullets = [
                el.get(_qn("val"))
                for el in numbering_el.findall(f".//{_qn('lvlText')}")
                if el.get(_qn("val")) in ("\u2014", "\u2013")
            ]
            self.assertIn(expected_char, bullets)

            full_text = "\n".join(p.text for p in doc.raw_doc.paragraphs)
            self.assertIn(f"Примечание {expected_char} ", full_text)
            self.assertIn(f"Пример {expected_char} ", full_text)
            self.assertIn(f"Таблица 1 {expected_char} Заголовок", full_text)
            self.assertIn(f"где\tx\u00A0{expected_char}\tвеличина.", full_text)

            # Проверяем сохранение исходного формата ГОСТ 7.32-2017
            doc_gost = create_document(presets.gost_732_2017(Basics(dash=dash_style)))
            add_formula(doc_gost, omml_run("x"), number_str="1", explication=[("x", "величина")])
            full_text_gost = "\n".join(p.text for p in doc_gost.raw_doc.paragraphs)
            self.assertIn(f"где\tx\t{expected_char}\tвеличина.", full_text_gost)


class TestTask03LibraryApiAndEnums(unittest.TestCase):
    """Проверка Задачи 0.3: Enums, публичный API вставки текста и списков, динамическая геометрия."""

    def test_enums_and_list_wrappers_use_add_text_and_style_ids(self) -> None:
        doc = create_document(StandardPreset.VKR_DIK_2018)
        add_heading(doc, "Тестовый раздел", level=1)
        p_norm = add_text(
            doc,
            [Span("Термин", style=CharacterStyle.TERM_BOLD), " ", Span("code()", style=CharacterStyle.INLINE_CODE)],
            style=ParagraphStyle.NORMAL,
        )
        self.assertEqual(p_norm.style.name, "Normal")

        dash_ps = add_dash_list(doc, ["Пункт 1", "Пункт 2"], auto_punctuate=True)
        self.assertEqual(dash_ps[0].style.name, ParagraphStyle.LIST_DASH.value)
        self.assertTrue(dash_ps[0].text.endswith(","))
        self.assertTrue(dash_ps[1].text.endswith("."))

        # Проверка защиты от запрещённых букв (ё, з, й, о, ч, ъ, ы, ь) при >7 элементах
        letter_ps = add_list(doc, [f"элемент {i}" for i in range(1, 10)], kind=ListKind.LETTER, auto_punctuate=False)
        self.assertEqual(letter_ps[6].text, "элемент 7")
        self.assertEqual(letter_ps[7].text, "элемент 8")
        self.assertEqual(letter_ps[8].text, "элемент 9")
        self.assertFalse(letter_ps[6].text.startswith("ж) "))
        self.assertFalse(letter_ps[7].text.startswith("и) "))
        self.assertFalse(letter_ps[8].text.startswith("к) "))
        nid_zh = int(letter_ps[6]._p.find(f".//{_qn('numId')}").get(_qn("val")))
        nid_i = int(letter_ps[7]._p.find(f".//{_qn('numId')}").get(_qn("val")))
        self.assertNotEqual(nid_zh, nid_i)

        bib_ps = add_bibliography(doc, ["Источник 1"])
        self.assertEqual(bib_ps[0].style.name, ParagraphStyle.BIBLIOGRAPHY.value)

    def test_quick_styles_count_and_dynamic_formula_tabs(self) -> None:
        doc_vkr = create_document(StandardPreset.VKR_DIK_2018)
        doc_gost = create_document(StandardPreset.GOST_732_2017)

        self.assertAlmostEqual(doc_vkr.config.body_width_mm, 175.0)
        self.assertAlmostEqual(doc_gost.config.body_width_mm, 165.0)

        quick_styles = [s for s in doc_gost.raw_doc.styles if s.quick_style]
        self.assertEqual(len(quick_styles), 36)

        f_vkr = doc_vkr.raw_doc.styles[ParagraphStyle.FORMULA.value]
        f_gost = doc_gost.raw_doc.styles[ParagraphStyle.FORMULA.value]
        tabs_vkr = [int(t.get(_qn("pos"))) for t in f_vkr._element.findall(f".//{_qn('tab')}")]
        tabs_gost = [int(t.get(_qn("pos"))) for t in f_gost._element.findall(f".//{_qn('tab')}")]
        self.assertEqual(tabs_vkr, [doc_vkr.config.center_tab_dxa, doc_vkr.config.body_width_dxa])
        self.assertEqual(tabs_gost, [doc_gost.config.center_tab_dxa, doc_gost.config.body_width_dxa])
        self.assertEqual(tabs_vkr, [4960, 9921])
        self.assertEqual(tabs_gost, [4677, 9354])


class TestTask2Gost732Features(unittest.TestCase):
    """Проверка Задачи 2: специфические требования и элементы ГОСТ 7.32-2017."""

    def test_gost_preset_differences_and_footnotes(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        raw = doc.raw_doc
        sec = raw.sections[0]
        self.assertAlmostEqual(sec.left_margin.mm, 30.0, places=1)
        self.assertAlmostEqual(sec.right_margin.mm, 15.0, places=1)
        self.assertAlmostEqual(sec.top_margin.mm, 20.0, places=1)
        self.assertAlmostEqual(sec.bottom_margin.mm, 20.0, places=1)
        self.assertEqual(doc.config.header_footer.page_number.where, "bottom")
        self.assertIsNone(doc.config.header_footer.doc_code)

        # Заголовок 1 слева с отступом 1.25 см без all_caps
        h1 = raw.styles[ParagraphStyle.HEADING_1.value]
        self.assertAlmostEqual(h1.paragraph_format.first_line_indent.cm, 1.25, places=2)
        caps_el = h1._element.find(f".//{_qn('caps')}")
        self.assertIsNotNone(caps_el)
        self.assertEqual(caps_el.get(_qn("val")), "0")

        # Сноски без закрывающей скобки и поддержка '*'
        p = add_text(doc, "Текст")
        doc.add_footnote(p, "Первая сноска")
        doc.add_footnote(p, "Сноска со звездочкой", mark="*")
        doc.finalize()
        fn_xml = etree.tostring(doc.footnotes.footnotes_el, encoding="unicode")
        self.assertNotIn(")", fn_xml)
        self.assertIn("*", fn_xml)

    def test_appendix_code_validation_and_nir_elements(self) -> None:
        self.assertEqual(validate_appendix_code("А"), "А")
        self.assertEqual(gost_appendix_code(7), "И")  # Ё, З пропущены -> Ж(6), И(7)
        for bad in ("Ё", "З", "Й", "О", "Ч", "Ъ", "Ы", "Ь", "I", "O"):
            with self.assertRaises(ValueError):
                validate_appendix_code(bad)

        doc = create_document(StandardPreset.GOST_732_2017)
        add_nir_title_page(
            doc,
            NirTitlePageData(
                ministry=["Минобрнауки России"],
                org_full_name="Организация",
                org_short_name="ОРГ",
                udk="001.891",
                approved_by=ApprovalBlock("УТВЕРЖДАЮ", ["Директор"], "А.А. Иванов"),
                nir_title="Название НИР",
                report_title="Название отчета",
                supervisors=[SupervisorEntry("Руководитель НИР", "Б.Б. Петров")],
                place="Москва",
                year=2026,
            ),
        )
        add_executors_list(doc, [ExecutorEntry("Исполнитель", "В.В. Сидоров", "раздел 1")])
        add_nir_abstract(
            doc,
            NirAbstractData(
                keywords=["отчет", "нир", "гост", "стиль", "шаблон"],
                paragraphs=["Объектом является документ."],
                pages=10,
                figures=1,
                tables=1,
                sources=2,
                appendices=1,
            ),
        )
        add_nir_terms(doc, [("Бета", "второй термин."), ("Альфа", "первый термин;")])
        add_nir_abbreviations(doc, [("НИР", "научно-исследовательская работа.")])
        p_app = add_appendix_heading(doc, "А", AppendixStatus.MANDATORY, "Заголовок с прописной")

        all_text = "\n".join(p.text for p in doc.raw_doc.paragraphs)
        self.assertIn("Альфа \u2014 первый термин", all_text)
        self.assertNotIn("первый термин;", all_text)
        self.assertIn("ОТЧЕТ, НИР, ГОСТ, СТИЛЬ, ШАБЛОН", all_text)
        self.assertIn("Заголовок с прописной", p_app.text)


class TestTask3DotxTemplates(unittest.TestCase):
    """Проверка Задачи 3: валидная структура .dotx для ВКР и ГОСТ 7.32-2017."""

    def test_dotx_content_types_and_clean_body(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            for preset, exp_header_text in (
                (StandardPreset.VKR_DIK_2018, "41287462.ДП26.101201109 81"),
                (StandardPreset.GOST_732_2017, ""),
            ):
                out_path = Path(tmp) / f"{preset.value}.dotx"
                build_dotx_template(out_path, config=preset)
                self.assertTrue(out_path.is_file())

                with zipfile.ZipFile(out_path, "r") as zf:
                    names = set(zf.namelist())
                    self.assertIn("[Content_Types].xml", names)
                    self.assertIn("word/styles.xml", names)
                    self.assertIn("word/numbering.xml", names)
                    self.assertIn("word/settings.xml", names)

                    ct = zf.read("[Content_Types].xml").decode("utf-8")
                    self.assertIn(WML_TEMPLATE_MAIN, ct)
                    self.assertNotIn(WML_DOC_MAIN, ct)

                    doc_xml = etree.fromstring(zf.read("word/document.xml"))
                    body_paras = doc_xml.findall(f".//{_qn('body')}/{_qn('p')}")
                    self.assertEqual(len(body_paras), 1)

                    if exp_header_text:
                        hdr_files = [n for n in names if n.startswith("word/header") and n.endswith(".xml")]
                        self.assertTrue(
                            any(exp_header_text in zf.read(f).decode("utf-8") for f in hdr_files),
                            "В шаблоне ВКР должен присутствовать верхний колонтитул с кодом документа",
                        )
                    else:
                        ftr_files = [n for n in names if n.startswith("word/footer") and n.endswith(".xml")]
                        self.assertTrue(
                            any("PAGE" in zf.read(f).decode("utf-8") for f in ftr_files),
                            "В шаблоне ГОСТ 7.32-2017 должен присутствовать нижний колонтитул с полем PAGE",
                        )


class TestEditingAndConversion(unittest.TestCase):
    """Проверка неразрушающего открытия, редактирования в любом месте и перевода в пресет ГОСТ/ВКР."""

    def test_open_dotx_and_save_docx(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            dotx_path = Path(tmp) / "gost_tpl.dotx"
            out_docx = Path(tmp) / "filled.docx"
            build_dotx_template(dotx_path, config=StandardPreset.GOST_732_2017)

            doc = open_document(dotx_path, config=StandardPreset.GOST_732_2017)
            doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False)
            doc.add_text("Текст отчёта из шаблона.")
            doc.add_digit_list(["Пункт 1", "Пункт 2"])
            doc.save(out_docx)

            with zipfile.ZipFile(out_docx, "r") as zf:
                ct = zf.read("[Content_Types].xml").decode("utf-8")
                self.assertIn(WML_DOC_MAIN, ct)
                self.assertNotIn(WML_TEMPLATE_MAIN, ct)

            reopened = docx.Document(str(out_docx))
            texts = [p.text for p in reopened.paragraphs if p.text]
            self.assertIn("ВВЕДЕНИЕ", texts)
            self.assertIn("Текст отчёта из шаблона.", texts)
            self.assertEqual(
                [p.style.name for p in reopened.paragraphs if "Пункт" in p.text],
                [ParagraphStyle.LIST_DIGIT.value, ParagraphStyle.LIST_DIGIT.value],
            )

    def test_non_destructive_open_preserves_existing_lists_footnotes_tables_landscape(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src_path = Path(tmp) / "mixed_existing.docx"
            out_path = Path(tmp) / "edited_mixed.docx"

            raw = docx.Document()
            raw.add_heading("1 Входной раздел", level=1)
            p_intro = raw.add_paragraph("Исходный абзац со старой сноской.")
            fn_mgr = FootnoteManager(raw, closing_paren=False)
            fn_mgr.add_footnote(p_intro, "Старая сноска 1")

            p_bullet = raw.add_paragraph("Исходный буллит", style="List Bullet")
            raw_bullet_num_id = p_bullet._p.find(f".//{_qn('numId')}")
            # Второстепенная таблица без границ (макетная/подписная)
            borderless_tbl = raw.add_table(rows=1, cols=2)
            borderless_tbl.cell(0, 0).text = "УТВЕРЖДАЮ"
            borderless_tbl.cell(0, 1).text = "Исполнитель"

            # Альбомная вторая секция
            sec_land = raw.add_section(WD_SECTION.NEW_PAGE)
            sec_land.orientation = WD_ORIENT.LANDSCAPE
            sec_land.page_width, sec_land.page_height = Mm(297), Mm(210)
            raw.add_paragraph("Широкая альбомная страница.")

            fn_mgr.finalize_blob()
            raw.save(str(src_path))

            doc = open_document(src_path, config=StandardPreset.GOST_732_2017, apply_preset=False)
            self.assertEqual(doc.footnotes.count_existing(), 1)

            anchor = doc.find_paragraph("Исходный буллит")
            with doc.insert_after(anchor):
                doc.add_digit_list(["Добавленный ГОСТ-пункт А", "Добавленный ГОСТ-пункт Б"])
            p_land = doc.find_paragraph("Широкая альбомная страница.")
            doc.add_footnote(p_land, "Добавленная сноска 2")
            doc.save(out_path)

            # Проверяем сохранность старого списка, нумерации, сносок и альбомной секции
            with zipfile.ZipFile(out_path, "r") as zf:
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))
                fn_xml = etree.fromstring(zf.read("word/footnotes.xml"))
                abs_els = num_xml.findall(_qn("abstractNum"))
                num_els = num_xml.findall(_qn("num"))
                # В word/numbering.xml все abstractNum обязаны идти строго перед num
                children = list(num_xml)
                last_abs_idx = max(children.index(el) for el in abs_els)
                first_num_idx = min(children.index(el) for el in num_els)
                self.assertLess(last_abs_idx, first_num_idx)

                fn_ids = {fn.get(_qn("id")) for fn in fn_xml.findall(_qn("footnote"))}
                self.assertIn("1", fn_ids)
                self.assertIn("2", fn_ids)
                fn_texts = "".join(fn_xml.itertext())
                self.assertIn("Старая сноска 1", fn_texts)
                self.assertIn("Добавленная сноска 2", fn_texts)

            check_raw = docx.Document(str(out_path))
            self.assertEqual(check_raw.sections[1].orientation, WD_ORIENT.LANDSCAPE)
            self.assertGreater(check_raw.sections[1].page_width, check_raw.sections[1].page_height)
            re_bullet = next(p for p in check_raw.paragraphs if p.text == "Исходный буллит")
            self.assertEqual(re_bullet.style.name, "List Bullet")
            if raw_bullet_num_id is not None:
                # numId у старого списка либо остался через стиль List Bullet, либо сохранён в numbering.xml
                self.assertTrue(len(num_els) >= 2)
            # Безрамочная таблица осталась без границ
            tbl_pr = check_raw.tables[0]._tbl.tblPr
            self.assertIsNone(tbl_pr.find(_qn("tblBorders")))

    def test_search_positional_insertion_and_remove(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False)
        doc.add_text("Вводный абзац.")
        doc.add_heading("1 Основная часть", level=1)
        doc.add_text("Первый абзац.")
        doc.add_text("{{PLACEHOLDER}}")
        doc.add_text("Второй абзац.")
        doc.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False)
        doc.add_text("Итоги работы.")

        h_main = doc.find_heading("Основная часть", level=1)
        self.assertIsNotNone(h_main)
        self.assertEqual(len(doc.find_paragraphs("абзац")), 3)

        # Замена якоря-плейсхолдера позиционной вставкой списка
        with doc.insert_before("{{PLACEHOLDER}}", replace_anchor=True):
            doc.add_digit_list(["Шаг 1", "Шаг 2"], auto_punctuate=False)

        # Вставка абзаца строго после "Первый абзац."
        doc.insert_text_after("Первый абзац.", "Вставка сразу после первого.")

        # Вставка таблицы в конец раздела "Основная часть" (перед "ЗАКЛЮЧЕНИЕ")
        with doc.insert_at_section_end("Основная часть"):
            doc.add_table(
                [["Параметр", "Значение"]],
                [["Точность", "99 %"]],
                [60.0, 105.0],
                caption_num="1",
                caption_title="Показатели",
            )

        # Вставка перед "Итоги работы." и удаление лишнего
        temp_p = doc.insert_text_before("Итоги работы.", "Черновой абзац на удаление.")
        doc.remove_block(temp_p)
        p_out = doc.find_paragraph("Итоги работы.")
        update_paragraph(p_out, "Обновлённые итоги работы.", style=ParagraphStyle.NORMAL)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "pos_edit.docx"
            doc.save(out_path)
            reopened = docx.Document(str(out_path))
            texts = [p.text for p in reopened.paragraphs]
            self.assertNotIn("{{PLACEHOLDER}}", texts)
            self.assertNotIn("Черновой абзац на удаление.", texts)
            self.assertIn("Обновлённые итоги работы.", texts)

            i1 = texts.index("Первый абзац.")
            i_ins = texts.index("Вставка сразу после первого.")
            i_s1 = texts.index("Шаг 1")
            i_s2 = texts.index("Шаг 2")
            i2 = texts.index("Второй абзац.")
            i_cap = texts.index("Таблица 1 — Показатели")
            i_concl = texts.index("ЗАКЛЮЧЕНИЕ")

            self.assertEqual(i_ins, i1 + 1)
            self.assertLess(i_ins, i_s1)
            self.assertLess(i_s1, i_s2)
            self.assertLess(i_s2, i2)
            self.assertLess(i2, i_cap)
            self.assertLess(i_cap, i_concl)

            # Проверим порядок XML-элементов body: таблица перед ЗАКЛЮЧЕНИЕ
            body_children = list(reopened._body._body)
            tbl_idx = next(i for i, el in enumerate(body_children) if el.tag == _qn("tbl"))
            concl_idx = body_children.index(reopened.paragraphs[i_concl]._p)
            self.assertLess(tbl_idx, concl_idx)

    def test_replace_text_split_runs_and_placeholders_preserve_objects(self) -> None:
        cfg_code = presets.vkr_dik_2018()
        cfg_code.header_footer.doc_code.text = "{{DOC_CODE}}"
        doc = create_document(cfg_code)
        p_split = doc.raw_doc.add_paragraph(style=ParagraphStyle.NORMAL.value)
        r1 = p_split.add_run("Автор: {{AUT")
        r1.bold = True
        r2 = p_split.add_run("HOR")
        r2.italic = True
        p_split.add_run("}} выполнил проект.")

        p_fn = doc.add_text(["Модуль ", Span("core.py", style=CharacterStyle.INLINE_CODE), " описан для {{ORG}}."])
        doc.add_footnote(p_fn, "Примечание для {{ORG}}")
        doc.add_formula(omml_run("x = a + b"), number_str="1")
        doc.add_table([["Поле", "Значение"]], [["Заказчик", "{{ORG}}"]], [60.0, 105.0])

        replaced = doc.fill_placeholders({
            "AUTHOR": "Петров П.П.",
            "ORG": "ООО «Вектор»",
            "DOC_CODE": "12345.ДП26",
        })
        self.assertGreaterEqual(replaced, 3)
        extra_rep = doc.replace_text("выполнил проект", "завершил расчёт")
        self.assertEqual(extra_rep, 1)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "replaced.docx"
            doc.save(out_path)
            reopened = docx.Document(str(out_path))

            p_author = next(p for p in reopened.paragraphs if "Автор:" in p.text)
            self.assertEqual(p_author.text, "Автор: Петров П.П. завершил расчёт.")
            self.assertTrue(p_author.runs[0].bold)

            p_org = next(p for p in reopened.paragraphs if "Модуль " in p.text)
            self.assertIn("ООО «Вектор»", p_org.text)
            self.assertIsNotNone(p_org._p.find(f".//{_qn('footnoteReference')}"))
            self.assertEqual(reopened.tables[0].cell(1, 1).text, "ООО «Вектор»")

            # Замена сработала и в колонтитуле VKR с кодом документа
            hdr_text = "".join(p.text for p in reopened.sections[0].header.paragraphs)
            self.assertIn("12345.ДП26", hdr_text)
            # Формула осталась нетронутой
            self.assertGreater(len(reopened._body._body.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")), 0)

    def test_table_editing_helpers(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        doc.add_table(
            [["Код", "Наименование"]],
            [["01", "Блок А"], ["02", "Блок Б"]],
            [40.0, 125.0],
            caption_num="1",
            caption_title="Состав изделия",
        )

        tbl = find_table(doc, caption_query="Состав изделия")
        self.assertIsNotNone(tbl)
        set_table_cell(tbl, 1, 1, "Блок А (модерн.)")
        append_table_row(tbl, ["03", "Блок В"])
        insert_table_row(tbl, 2, ["01а", "Промежуточный блок"])
        delete_table_row(tbl, 3)  # удаляем "02 Блок Б"

        self.assertEqual(len(tbl.rows), 4)  # header + 3 data rows
        self.assertEqual(tbl.cell(1, 1).text, "Блок А (модерн.)")
        self.assertEqual(tbl.cell(2, 0).text, "01а")
        self.assertEqual(tbl.cell(3, 1).text, "Блок В")
        # Вставленная строка не должна унаследовать tblHeader от шапки
        for r_idx in (1, 2, 3):
            trPr = tbl.rows[r_idx]._tr.find(_qn("trPr"))
            if trPr is not None:
                self.assertIsNone(trPr.find(_qn("tblHeader")))

    def test_convert_to_preset_gost_and_vkr_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            raw_path = Path(tmp) / "raw_unformatted.docx"
            gost_path = Path(tmp) / "converted_gost.docx"
            vkr_path = Path(tmp) / "converted_vkr.docx"

            raw = docx.Document()
            h_rep = raw.add_heading("Реферат", level=1)
            h_intro = raw.add_heading("Введение", level=1)
            h_sec = raw.add_heading("1 Общие положения", level=1)
            for hp in (h_sec, h_intro, h_rep):
                hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if hp.runs:
                    hp.runs[0].font.color.rgb = RGBColor(0x00, 0x33, 0x99)
                    hp.runs[0].font.name = "Arial"

            p_body = raw.add_paragraph("Основной текст отчёта с прямым форматированием.")
            p_body.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_body.runs[0].font.name = "Arial"
            p_body.runs[0].font.size = Pt(10)
            p_body.runs[0].font.color.rgb = RGBColor(0xAA, 0x00, 0x00)

            raw.add_paragraph("Пункт списка дефисами", style="List Bullet")
            raw.add_paragraph("Нумерованный пункт", style="List Number")

            fn_mgr = FootnoteManager(raw, closing_paren=True)
            fn_mgr.add_footnote(p_body, "Источник сноски")
            fn_mgr.finalize_blob()

            # Таблица без границ (не должна получить сетку) и таблица с сеткой
            t_layout = raw.add_table(rows=1, cols=2)
            t_layout.cell(0, 0).text = "Макет слева"
            t_layout.cell(0, 1).text = "Макет справа"
            t_data = raw.add_table(rows=2, cols=2, style="Table Grid")
            t_data.cell(0, 0).text = "Колонка 1"
            t_data.cell(0, 1).text = "Колонка 2"
            t_data.cell(1, 0).text = "Знач 1"
            t_data.cell(1, 1).text = "Знач 2"

            raw.save(str(raw_path))

            # 1) Перевод в ГОСТ 7.32-2017 при открытии
            doc = open_document(
                raw_path,
                config=StandardPreset.GOST_732_2017,
                apply_preset=True,
                restyle_tables=True,
            )
            doc.save(gost_path)

            gost_raw = docx.Document(str(gost_path))
            self.assertAlmostEqual(gost_raw.sections[0].right_margin.mm, 15.0, delta=0.5)
            self.assertAlmostEqual(gost_raw.sections[0].left_margin.mm, 30.0, delta=0.5)
            self.assertIn(
                ParagraphStyle.HEADING_NO_TOC.value,
                [p.style.name for p in gost_raw.paragraphs if "Реферат" in p.text],
            )
            self.assertIn(
                ParagraphStyle.HEADING_UNNUMBERED.value,
                [p.style.name for p in gost_raw.paragraphs if "Введение" in p.text],
            )
            self.assertIn(
                ParagraphStyle.HEADING_1.value,
                [p.style.name for p in gost_raw.paragraphs if "Общие положения" in p.text],
            )
            p_re = next(p for p in gost_raw.paragraphs if "Основной текст отчёта" in p.text)
            self.assertIsNone(p_re.alignment)  # прямое выравнивание LEFT очищено в пользу стиля
            self.assertIsNone(p_re.runs[0].font.color.rgb)
            # Сноска в ГОСТ 7.32-2017 — без скобки ')'
            with zipfile.ZipFile(gost_path, "r") as zf:
                fn_text = zf.read("word/footnotes.xml").decode("utf-8")
                self.assertNotIn(">)<", fn_text)
                ftr_files = [n for n in zf.namelist() if n.startswith("word/footer") and n.endswith(".xml")]
                self.assertTrue(any("PAGE" in zf.read(f).decode("utf-8") for f in ftr_files))

            # Безрамочная таблица не получила видимых границ, таблица с данными оформлена
            self.assertIsNone(gost_raw.tables[0]._tbl.tblPr.find(_qn("tblBorders")))
            self.assertIsNotNone(gost_raw.tables[1]._tbl.tblPr.find(_qn("tblBorders")))
            self.assertEqual(gost_raw.tables[1].cell(0, 0).paragraphs[0].style.name, ParagraphStyle.TABLE_HEADER.value)

            # 2) Повторный перевод открытого документа в ВКР ДИК-2018
            cfg_vkr_target = presets.vkr_dik_2018()
            cfg_vkr_target.header_footer.doc_code.text = "99999.ДП26"
            rep_vkr = doc.convert_to_preset(cfg_vkr_target)
            self.assertIsInstance(rep_vkr, ConversionReport)
            doc.save(vkr_path)

            vkr_raw = docx.Document(str(vkr_path))
            self.assertAlmostEqual(vkr_raw.sections[0].right_margin.mm, 10.0, delta=0.5)
            with zipfile.ZipFile(vkr_path, "r") as zf:
                fn_text_vkr = zf.read("word/footnotes.xml").decode("utf-8")
                self.assertIn(">)<", fn_text_vkr)
                hdr_files = [n for n in zf.namelist() if n.startswith("word/header") and n.endswith(".xml")]
                self.assertTrue(any("99999.ДП26" in zf.read(f).decode("utf-8") for f in hdr_files))

            # 3) Обратный перевод в ГОСТ 7.32-2017 сбрасывает скобку и меняет поля назад
            rep_back = convert_to_preset(doc, StandardPreset.GOST_732_2017)
            self.assertEqual(rep_back.preset, StandardPreset.GOST_732_2017)
            back_path = Path(tmp) / "back_gost.docx"
            doc.save(back_path)
            back_raw = docx.Document(str(back_path))
            self.assertAlmostEqual(back_raw.sections[0].right_margin.mm, 15.0, delta=0.5)
            with zipfile.ZipFile(back_path, "r") as zf:
                self.assertNotIn(">)<", zf.read("word/footnotes.xml").decode("utf-8"))



class TestLetterListNativeNumbering(unittest.TestCase):
    """Проверка нативной нумерации Word для буквенных списков по п. 6.4.6 ГОСТ 7.32-2017."""

    def _inspect_list_numbering(self, doc, paragraphs):
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "list_test.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))
            self.assertIsNotNone(num_xml)

            # Парсим abstractNum: abstractNumId -> {numFmt, lvlText}
            abstract_nums = {}
            for abs_el in num_xml.findall(_qn("abstractNum")):
                abs_id = int(abs_el.get(_qn("abstractNumId")))
                lvl0 = abs_el.find(f"./{_qn('lvl')}[@{_qn('ilvl')}='0']")
                if lvl0 is None:
                    lvl0 = abs_el.find(_qn("lvl"))
                num_fmt = lvl0.find(_qn("numFmt")).get(_qn("val")) if lvl0.find(_qn("numFmt")) is not None else None
                lvl_text = lvl0.find(_qn("lvlText")).get(_qn("val")) if lvl0.find(_qn("lvlText")) is not None else None
                abstract_nums[abs_id] = {"numFmt": num_fmt, "lvlText": lvl_text}

            # Парсим num: numId -> {abstractNumId, startOverride, numFmt, lvlText}
            nums = {}
            for num_el in num_xml.findall(_qn("num")):
                nid = int(num_el.get(_qn("numId")))
                abs_ref = int(num_el.find(_qn("abstractNumId")).get(_qn("val")))
                so_el = num_el.find(f".//{_qn('startOverride')}")
                start_override = int(so_el.get(_qn("val"))) if so_el is not None else None
                nums[nid] = {
                    "abstractNumId": abs_ref,
                    "startOverride": start_override,
                    "numFmt": abstract_nums.get(abs_ref, {}).get("numFmt"),
                    "lvlText": abstract_nums.get(abs_ref, {}).get("lvlText"),
                }

            # Собираем numId из paragraphs
            para_num_ids = []
            for p in paragraphs:
                num_pr = p._p.find(f".//{_qn('numPr')}")
                self.assertIsNotNone(num_pr, "У абзаца списка отсутствует w:numPr")
                num_id_el = num_pr.find(_qn("numId"))
                self.assertIsNotNone(num_id_el, "У w:numPr отсутствует w:numId")
                para_num_ids.append(int(num_id_el.get(_qn("val"))))

            unique_num_ids = list(dict.fromkeys(para_num_ids))
            start_overrides = [nums[nid]["startOverride"] for nid in unique_num_ids]
            segment_sizes = [para_num_ids.count(nid) for nid in unique_num_ids]

            return {
                "para_num_ids": para_num_ids,
                "unique_num_ids": unique_num_ids,
                "nums": nums,
                "start_overrides": start_overrides,
                "segment_sizes": segment_sizes,
            }

    def test_strict_gost_letters_7_items(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        items = [f"элемент {i}" for i in range(1, 8)]
        ps = add_letter_list(doc, items, strict_gost_letters=True)
        self.assertEqual(len(ps), 7)

        info = self._inspect_list_numbering(doc, ps)
        self.assertEqual(len(info["unique_num_ids"]), 1)
        self.assertEqual(info["start_overrides"], [1])
        self.assertEqual(info["segment_sizes"], [7])

        for p in ps:
            self.assertFalse(p.text.startswith(("а) ", "и) ")))
            nid = int(p._p.find(f".//{_qn('numId')}").get(_qn("val")))
            self.assertGreater(nid, 0)
            self.assertEqual(info["nums"][nid]["numFmt"], "russianLower")
            self.assertEqual(info["nums"][nid]["lvlText"], "%1)")

    def test_strict_gost_letters_8_items(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        items = [f"элемент {i}" for i in range(1, 9)]
        ps = add_letter_list(doc, items, strict_gost_letters=True)
        self.assertEqual(len(ps), 8)

        info = self._inspect_list_numbering(doc, ps)
        self.assertEqual(len(info["unique_num_ids"]), 2)
        self.assertEqual(info["start_overrides"], [1, 9])
        self.assertEqual(info["segment_sizes"], [7, 1])

        # Элементы 0..6 на первом numId, элемент 7 на втором
        nid1, nid2 = info["unique_num_ids"]
        for p in ps[:7]:
            self.assertEqual(int(p._p.find(f".//{_qn('numId')}").get(_qn("val"))), nid1)
            self.assertFalse(p.text.startswith(("а) ", "ж) ")))
            self.assertEqual(info["nums"][nid1]["numFmt"], "russianLower")
        self.assertEqual(int(ps[7]._p.find(f".//{_qn('numId')}").get(_qn("val"))), nid2)
        self.assertFalse(ps[7].text.startswith(("и) ", "з) ")))
        self.assertEqual(info["nums"][nid2]["numFmt"], "russianLower")

    def test_strict_gost_letters_25_items(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        items = [f"элемент {i}" for i in range(1, 26)]
        ps = add_letter_list(doc, items, strict_gost_letters=True)
        self.assertEqual(len(ps), 25)

        info = self._inspect_list_numbering(doc, ps)
        self.assertEqual(len(info["unique_num_ids"]), 5)
        self.assertEqual(info["start_overrides"], [1, 9, 15, 24, 27])
        self.assertEqual(info["segment_sizes"], [7, 5, 8, 2, 3])

        for p in ps:
            self.assertFalse(p.text.startswith(("а) ", "и) ")))
            nid = int(p._p.find(f".//{_qn('numId')}").get(_qn("val")))
            self.assertGreater(nid, 0)
            self.assertEqual(info["nums"][nid]["numFmt"], "russianLower")
            self.assertEqual(info["nums"][nid]["lvlText"], "%1)")

    def test_strict_gost_letters_26_and_30_items_switches_to_decimal(self) -> None:
        for count in (26, 30):
            doc = create_document(StandardPreset.GOST_732_2017)
            items = [f"пункт {i}" for i in range(1, count + 1)]
            ps = add_letter_list(doc, items, strict_gost_letters=True)
            self.assertEqual(len(ps), count)

            info = self._inspect_list_numbering(doc, ps)
            self.assertEqual(len(info["unique_num_ids"]), 1)
            self.assertEqual(info["start_overrides"], [1])
            self.assertEqual(info["segment_sizes"], [count])

            common_nid = info["unique_num_ids"][0]
            self.assertGreater(common_nid, 0)
            self.assertEqual(info["nums"][common_nid]["numFmt"], "decimal")
            self.assertEqual(info["nums"][common_nid]["lvlText"], "%1)")

            for p in ps:
                self.assertEqual(int(p._p.find(f".//{_qn('numId')}").get(_qn("val"))), common_nid)
                self.assertFalse(p.text.startswith(("1) ", "а) ")))

    def test_strict_gost_letters_false_keeps_single_russian_lower(self) -> None:
        for count in (8, 30):
            doc = create_document(StandardPreset.GOST_732_2017)
            items = [f"пункт {i}" for i in range(1, count + 1)]
            ps = add_letter_list(doc, items, strict_gost_letters=False)
            self.assertEqual(len(ps), count)

            info = self._inspect_list_numbering(doc, ps)
            self.assertEqual(len(info["unique_num_ids"]), 1)
            self.assertEqual(info["start_overrides"], [1])
            self.assertEqual(info["segment_sizes"], [count])

            common_nid = info["unique_num_ids"][0]
            self.assertGreater(common_nid, 0)
            self.assertEqual(info["nums"][common_nid]["numFmt"], "russianLower")
            self.assertEqual(info["nums"][common_nid]["lvlText"], "%1)")

            for p in ps:
                self.assertEqual(int(p._p.find(f".//{_qn('numId')}").get(_qn("val"))), common_nid)
                self.assertFalse(p.text.startswith(("а) ", "1) ")))



class TestMultilevelListsAndIndents(unittest.TestCase):
    """Проверка нативной многоуровневой нумерации Word и режимов отступов (ZERO / STAIRCASE)."""

    def test_multilevel_schemes_structure_and_no_pstyle(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "multilevel_test.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))
            self.assertIsNotNone(num_xml)

            # Проверяем abstractNum для LIST_DASH (3), LIST_ALPHA (4), LIST_DIGIT (5)
            abs_by_id = {int(el.get(_qn("abstractNumId"))): el for el in num_xml.findall(_qn("abstractNum"))}
            self.assertIn(3, abs_by_id)
            self.assertIn(4, abs_by_id)
            self.assertIn(5, abs_by_id)

            for aid, expected_fmt in ((3, "bullet"), (4, "russianLower"), (5, "decimal")):
                abs_el = abs_by_id[aid]
                mlt = abs_el.find(_qn("multiLevelType"))
                self.assertIsNotNone(mlt)
                self.assertEqual(mlt.get(_qn("val")), "multilevel")

                lvls = abs_el.findall(_qn("lvl"))
                self.assertGreaterEqual(len(lvls), 2)
                for lvl in lvls:
                    ilvl = int(lvl.get(_qn("ilvl")))
                    # Требование: убери pStyle из всех w:lvl
                    self.assertIsNone(lvl.find(_qn("pStyle")), f"w:pStyle найден внутри abstractNum {aid} ilvl {ilvl}")
                    # Требование: suff = space на каждом уровне
                    suff = lvl.find(_qn("suff"))
                    self.assertIsNotNone(suff)
                    self.assertEqual(suff.get(_qn("val")), "space")

                    nf = lvl.find(_qn("numFmt"))
                    self.assertEqual(nf.get(_qn("val")), expected_fmt)

                    # Требование: плейсхолдер %1), %2) для нумерованных
                    lt = lvl.find(_qn("lvlText")).get(_qn("val"))
                    if expected_fmt == "bullet":
                        self.assertEqual(lt, doc.config.dash_char)
                    else:
                        self.assertEqual(lt, f"%{ilvl + 1})")

    def test_indent_modes_zero_and_staircase(self) -> None:
        # Вариант А (дефолт ZERO): ilvl=0 -> (0, 709), ilvl=1 -> (0, 992)
        doc_zero = create_document(StandardPreset.GOST_732_2017)
        digit_abs_id = doc_zero.config.numbering["list_digit"].abstract_id
        self.assertEqual(doc_zero.config.basics.nested_list_mode, NestedListIndentMode.ZERO)

        with tempfile.TemporaryDirectory() as tmp:
            p_zero = Path(tmp) / "zero.docx"
            doc_zero.save(p_zero)
            with zipfile.ZipFile(p_zero, "r") as zf:
                num_zero = etree.fromstring(zf.read("word/numbering.xml"))
            abs_dig_zero = next(el for el in num_zero.findall(_qn("abstractNum")) if int(el.get(_qn("abstractNumId"))) == digit_abs_id)
            lvl0_ind = abs_dig_zero.find(f"./{_qn('lvl')}[@{_qn('ilvl')}='0']/{_qn('pPr')}/{_qn('ind')}")
            lvl1_ind = abs_dig_zero.find(f"./{_qn('lvl')}[@{_qn('ilvl')}='1']/{_qn('pPr')}/{_qn('ind')}")
            self.assertEqual(int(lvl0_ind.get(_qn("left"))), 0)
            self.assertEqual(int(lvl0_ind.get(_qn("firstLine"))), 709)
            self.assertEqual(int(lvl1_ind.get(_qn("left"))), 0)
            self.assertEqual(int(lvl1_ind.get(_qn("firstLine"))), 992)

            # Вариант Б (STAIRCASE): ilvl=0 -> (0, 709), ilvl=1 -> (709, 709)
            doc_stair = create_document(
                presets.gost_732_2017(Basics(nested_list_mode=NestedListIndentMode.STAIRCASE))
            )
            p_stair = Path(tmp) / "stair.docx"
            doc_stair.save(p_stair)
            with zipfile.ZipFile(p_stair, "r") as zf:
                num_stair = etree.fromstring(zf.read("word/numbering.xml"))
            abs_dig_stair = next(el for el in num_stair.findall(_qn("abstractNum")) if int(el.get(_qn("abstractNumId"))) == digit_abs_id)
            lvl0_s_ind = abs_dig_stair.find(f"./{_qn('lvl')}[@{_qn('ilvl')}='0']/{_qn('pPr')}/{_qn('ind')}")
            lvl1_s_ind = abs_dig_stair.find(f"./{_qn('lvl')}[@{_qn('ilvl')}='1']/{_qn('pPr')}/{_qn('ind')}")
            self.assertEqual(int(lvl0_s_ind.get(_qn("left"))), 0)
            self.assertEqual(int(lvl0_s_ind.get(_qn("firstLine"))), 709)
            self.assertEqual(int(lvl1_s_ind.get(_qn("left"))), 709)
            self.assertEqual(int(lvl1_s_ind.get(_qn("firstLine"))), 709)

    def test_styles_xml_and_numbering_xml_cleanliness(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "clean.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                styles_xml = etree.fromstring(zf.read("word/styles.xml"))
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))

            style_ids = [el.get(_qn("styleId")) for el in styles_xml.findall(_qn("style"))]
            self.assertNotIn("GostListDigitNested", style_ids)

            # Проверяем, что стили списков не содержат w:ind (отступы берутся из numbering.xml)
            for sid in ("GostListDigit", "GostListAlpha", "GostListDash"):
                st_el = next(el for el in styles_xml.findall(_qn("style")) if el.get(_qn("styleId")) == sid)
                pPr = st_el.find(_qn("pPr"))
                self.assertIsNotNone(pPr)
                self.assertIsNone(pPr.find(_qn("ind")), f"w:ind обнаружен в стиле {sid}")
                # При этом в стиле есть привязка numPr к базовому numId
                self.assertIsNotNone(pPr.find(_qn("numPr")), f"w:numPr отсутствует в стиле {sid}")

            # abstractNumId = 6 отсутствует в numbering.xml (пропуск между list_digit=5 и bibliography=7)
            abs_ids = [int(el.get(_qn("abstractNumId"))) for el in num_xml.findall(_qn("abstractNum"))]
            self.assertNotIn(6, abs_ids)

    def test_empty_document_list_styles_binding_and_restarted_isolation(self) -> None:
        """Проверка привязки экспресс-стилей к базовым схемам нумерации в пустом документе и изоляции счётчиков."""
        doc = create_document(StandardPreset.GOST_732_2017)
        # Пустой инициализированный документ без вызовов add_*_list
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "empty_initialized.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                styles_xml = etree.fromstring(zf.read("word/styles.xml"))
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))

            base_num_ids: dict[str, int] = {}
            numbering_cfg = doc.config.numbering
            expected_abs_ids = {
                "GostListDash": numbering_cfg["list_dash"].abstract_id,
                "GostListAlpha": numbering_cfg["list_alpha"].abstract_id,
                "GostListDigit": numbering_cfg["list_digit"].abstract_id,
            }

            for sid, expected_aid in expected_abs_ids.items():
                st_el = next((el for el in styles_xml.findall(_qn("style")) if el.get(_qn("styleId")) == sid), None)
                self.assertIsNotNone(st_el, f"Стиль {sid} не найден в styles.xml")
                pPr = st_el.find(_qn("pPr"))
                self.assertIsNotNone(pPr, f"pPr отсутствует в стиле {sid}")

                # Ни в одном из трёх стилей в styles.xml нет w:ind
                self.assertIsNone(pPr.find(_qn("ind")), f"w:ind обнаружен в стиле {sid}")

                # Есть numPr с корректным порядком ilvl перед numId
                numPr = pPr.find(_qn("numPr"))
                self.assertIsNotNone(numPr, f"numPr отсутствует в стиле {sid}")
                children = [c.tag.split("}")[-1] for c in numPr]
                self.assertEqual(children, ["ilvl", "numId"], f"Порядок тегов в numPr стиля {sid}: {children}")

                ilvl_el = numPr.find(_qn("ilvl"))
                self.assertEqual(ilvl_el.get(_qn("val")), "0")

                numId_el = numPr.find(_qn("numId"))
                self.assertIsNotNone(numId_el)
                x = int(numId_el.get(_qn("val")))
                self.assertGreater(x, 0, f"numId {x} <= 0 для стиля {sid}")
                base_num_ids[sid] = x

                # В numbering.xml реально существует w:num w:numId="X"
                num_el = next((el for el in num_xml.findall(_qn("num")) if int(el.get(_qn("numId"))) == x), None)
                self.assertIsNotNone(num_el, f"w:num w:numId='{x}' не найден в numbering.xml для стиля {sid}")

                # w:num ссылается на соответствующий abstractNumId
                ab_ref = num_el.find(_qn("abstractNumId"))
                self.assertIsNotNone(ab_ref)
                self.assertEqual(int(ab_ref.get(_qn("val"))), expected_aid)

            # Ни в одном w:lvl списочных схем (LIST_DASH, LIST_ALPHA, LIST_DIGIT) внутри numbering.xml нет w:pStyle
            for aid in (numbering_cfg["list_dash"].abstract_id, numbering_cfg["list_alpha"].abstract_id, numbering_cfg["list_digit"].abstract_id):
                abs_el = next(el for el in num_xml.findall(_qn("abstractNum")) if int(el.get(_qn("abstractNumId"))) == aid)
                for lvl in abs_el.findall(_qn("lvl")):
                    self.assertIsNone(lvl.find(_qn("pStyle")), f"w:pStyle обнаружен в w:lvl списочной схемы {aid}")

            # Проверяем, что добавление нескольких списков через Python создаёт отдельные numId,
            # строго больше базовых, и перезапускает нумерацию с 1) / а)
            doc_with_lists = create_document(StandardPreset.GOST_732_2017)
            d_list1 = doc_with_lists.add_digit_list(["Цифра А", "Цифра Б"])
            d_list2 = doc_with_lists.add_digit_list(["Цифра В", "Цифра Г"])
            l_list1 = doc_with_lists.add_letter_list(["Буква 1", "Буква 2"])

            nid_d1 = int(d_list1[0]._p.find(f".//{_qn('numId')}").get(_qn("val")))
            nid_d2 = int(d_list2[0]._p.find(f".//{_qn('numId')}").get(_qn("val")))
            nid_l1 = int(l_list1[0]._p.find(f".//{_qn('numId')}").get(_qn("val")))

            # Все выделенные numId уникальны между списками и строго больше базовых numId
            all_base_nids = set(base_num_ids.values())
            self.assertNotIn(nid_d1, all_base_nids)
            self.assertNotIn(nid_d2, all_base_nids)
            self.assertNotIn(nid_l1, all_base_nids)
            self.assertNotEqual(nid_d1, nid_d2)
            for dynamic_nid in (nid_d1, nid_d2, nid_l1):
                self.assertGreater(dynamic_nid, max(all_base_nids))

    def test_add_digit_list_level_1_xml(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        doc.add_digit_list(["Вложенный пункт 1", "Вложенный пункт 2"], level=1)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "level1.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                doc_xml = etree.fromstring(zf.read("word/document.xml"))
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))

            # Проверяем w:ilvl="1" в document.xml
            p_els = [p for p in doc_xml.findall(f".//{_qn('p')}") if "".join(p.itertext()).startswith("Вложенный")]
            self.assertEqual(len(p_els), 2)
            nids = []
            for p_el in p_els:
                numPr = p_el.find(f".//{_qn('numPr')}")
                self.assertIsNotNone(numPr)
                self.assertEqual(numPr.find(_qn("ilvl")).get(_qn("val")), "1")
                nids.append(int(numPr.find(_qn("numId")).get(_qn("val"))))

            self.assertEqual(nids[0], nids[1])
            nid = nids[0]

            # Проверяем w:lvlOverride w:ilvl="1" / startOverride="1" в numbering.xml
            num_el = next(el for el in num_xml.findall(_qn("num")) if int(el.get(_qn("numId"))) == nid)
            ovr = num_el.find(f".//{_qn('lvlOverride')}")
            self.assertIsNotNone(ovr)
            self.assertEqual(ovr.get(_qn("ilvl")), "1")
            self.assertEqual(ovr.find(_qn("startOverride")).get(_qn("val")), "1")

    def test_combined_nesting_and_counter_isolation(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        let_ps = doc.add_letter_list([f"буква {i}" for i in range(1, 10)], level=0)
        dash_ps = doc.add_dash_list(["дефис вложенный 1", "дефис вложенный 2"], level=1)
        dig_ps = doc.add_digit_list(["цифра вложенная 1", "цифра вложенная 2"], level=1)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "combined.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))
            self.assertIsNotNone(num_xml)

            # Буквенный список: 9 элементов -> 2 numId (1-7 на 1-м, 8-9 на 2-м из-за пропуска з)
            let_nids = [int(p._p.find(f".//{_qn('numId')}").get(_qn("val"))) for p in let_ps]
            self.assertEqual(len(set(let_nids)), 2)
            for p in let_ps:
                self.assertEqual(p._p.find(f".//{_qn('ilvl')}").get(_qn("val")), "0")

            # Вложенные дефисы: ilvl="1"
            for p in dash_ps:
                self.assertEqual(p._p.find(f".//{_qn('ilvl')}").get(_qn("val")), "1")

            # Вложенные цифры: ilvl="1", единый numId с startOverride=1
            dig_nids = [int(p._p.find(f".//{_qn('numId')}").get(_qn("val"))) for p in dig_ps]
            self.assertEqual(len(set(dig_nids)), 1)
            for p in dig_ps:
                self.assertEqual(p._p.find(f".//{_qn('ilvl')}").get(_qn("val")), "1")

    def test_nested_letter_list_overflow_keeps_ilvl_1(self) -> None:
        doc = create_document(StandardPreset.GOST_732_2017)
        ps = doc.add_letter_list([f"вложенный {i}" for i in range(1, 27)], level=1, strict_gost_letters=True)
        self.assertEqual(len(ps), 26)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "overflow_level1.docx"
            doc.save(out_path)

            with zipfile.ZipFile(out_path, "r") as zf:
                num_xml = etree.fromstring(zf.read("word/numbering.xml"))
            self.assertIsNotNone(num_xml)

            nids = [int(p._p.find(f".//{_qn('numId')}").get(_qn("val"))) for p in ps]
            self.assertEqual(len(set(nids)), 1)
            common_nid = nids[0]

            for p in ps:
                self.assertEqual(p._p.find(f".//{_qn('ilvl')}").get(_qn("val")), "1")

            num_el = next(el for el in num_xml.findall(_qn("num")) if int(el.get(_qn("numId"))) == common_nid)
            # Должен указывать на abstractNumId=5 (decimal)
            self.assertEqual(int(num_el.find(_qn("abstractNumId")).get(_qn("val"))), 5)
            ovr = num_el.find(f".//{_qn('lvlOverride')}")
            self.assertEqual(ovr.get(_qn("ilvl")), "1")
            self.assertEqual(ovr.find(_qn("startOverride")).get(_qn("val")), "1")


class TestDikWhereExplication(unittest.TestCase):
    """Тестирование блока пояснений к формулам («где …») по методичке Д.И. Дика (ВКР)."""

    def test_gost_732_regression_no_right_tabs(self) -> None:
        """Регрессионный тест: для ГОСТ 7.32-2017 правые табуляторы не появляются, сохраняется классический формат."""
        doc = create_document(StandardPreset.GOST_732_2017)
        items = [
            ("ω₀", "частота среза, рад/с"),
            ("Tₙ(·)", "полином Чебышева n-го порядка"),
            ("n", "порядок фильтра"),
            ("ε", "параметр пульсаций"),
        ]
        ps = add_explication(doc, items)
        self.assertEqual(len(ps), 4)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "gost_expl.docx"
            doc.save(out_path)
            with zipfile.ZipFile(out_path, "r") as zf:
                doc_xml = etree.fromstring(zf.read("word/document.xml"))

        paras = doc_xml.find(_qn("body")).findall(_qn("p"))
        self.assertEqual(len(paras), 4)

        for p in paras:
            pPr = p.find(_qn("pPr"))
            tabs_el = pPr.find(_qn("tabs")) if pPr is not None else None
            if tabs_el is not None:
                # В ГОСТ 7.32 нет прямой правой табуляции на абзацах блока «где»
                right_tabs = [t for t in tabs_el.findall(_qn("tab")) if t.get(_qn("val")) == "right"]
                self.assertEqual(len(right_tabs), 0)

        # Проверяем текстовую структуру ГОСТ 7.32 (три левых табулятора: где\t...\t—\t...)
        self.assertTrue(paras[0].find(f".//{_qn('t')}").text.startswith("где"))
        full_text = "\n".join(p.text for p in doc.raw_doc.paragraphs)
        self.assertIn("где\tω₀\t—\tчастота среза, рад/с;", full_text)
        self.assertIn("\tTₙ(·)\t—\tполином Чебышева n-го порядка;", full_text)

    def test_dik_short_symbols_tabs_indents_and_runs(self) -> None:
        """Проверка коротких символов для ВКР Дика: P1 (right) < P2 (left), ind left==hanging==P2, структура строк."""
        doc = create_document(StandardPreset.VKR_DIK_2018)
        items = [
            ("ω₀", "частота среза, рад/с"),
            ("Tₙ(·)", "полином Чебышева n-го порядка"),
            ("n", "порядок фильтра"),
            ("ε", "параметр пульсаций"),
        ]
        ps = add_explication(doc, items, font_pt=12.0)
        self.assertEqual(len(ps), 4)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "dik_short.docx"
            doc.save(out_path)
            with zipfile.ZipFile(out_path, "r") as zf:
                doc_xml = etree.fromstring(zf.read("word/document.xml"))

        paras = doc_xml.find(_qn("body")).findall(_qn("p"))
        self.assertEqual(len(paras), 4)

        expected_p1, expected_p2 = _calc_dik_where_tabs_dxa([it[0] for it in items], 12.0)
        self.assertGreater(expected_p1, 0)
        self.assertGreater(expected_p2, expected_p1)

        for idx, p in enumerate(paras):
            pPr = p.find(_qn("pPr"))
            self.assertIsNotNone(pPr)

            # Проверка tabs
            tabs_el = pPr.find(_qn("tabs"))
            self.assertIsNotNone(tabs_el)
            tabs = tabs_el.findall(_qn("tab"))
            self.assertEqual(len(tabs), 2)
            self.assertEqual(tabs[0].get(_qn("val")), "right")
            self.assertEqual(int(tabs[0].get(_qn("pos"))), expected_p1)
            self.assertEqual(tabs[1].get(_qn("val")), "left")
            self.assertEqual(int(tabs[1].get(_qn("pos"))), expected_p2)

            # Проверка ind (left == hanging == pos_desc)
            ind_el = pPr.find(_qn("ind"))
            self.assertIsNotNone(ind_el)
            self.assertEqual(int(ind_el.get(_qn("left"))), expected_p2)
            self.assertEqual(int(ind_el.get(_qn("hanging"))), expected_p2)

            # Проверка jc (both)
            jc_el = pPr.find(_qn("jc"))
            self.assertIsNotNone(jc_el)
            self.assertEqual(jc_el.get(_qn("val")), "both")

            # Проверка keepNext: на строках 0..N-2 есть keepNext, на последней нет
            keep_el = pPr.find(_qn("keepNext"))
            if idx < len(paras) - 1:
                self.assertIsNotNone(keep_el)
                self.assertNotEqual(keep_el.get(_qn("val")), "0")
            else:
                self.assertTrue(keep_el is None or keep_el.get(_qn("val")) == "0")

        # Проверка порядка дочерних элементов pPr (ECMA-376)
        p0_tags = [el.tag.split("}")[-1] for el in paras[0].find(_qn("pPr"))]
        self.assertEqual(p0_tags, ["pStyle", "keepNext", "tabs", "ind", "jc"])

        # Проверка структуры 1-й строки: "где", tab, символ+тире, tab, описание
        p0_run_elems = [el.tag.split("}")[-1] + (": " + el.text if el.text else "") for r in paras[0].findall(_qn("r")) for el in r]
        self.assertEqual(p0_run_elems[0], "t: где")
        self.assertEqual(p0_run_elems[1], "tab")
        self.assertTrue(p0_run_elems[2].startswith("t: ω₀\u00A0"))
        self.assertEqual(p0_run_elems[3], "tab")

        # Проверка структуры 2-й строки: tab (без "где"), символ+тире, tab, описание
        p1_run_elems = [el.tag.split("}")[-1] + (": " + el.text if el.text else "") for r in paras[1].findall(_qn("r")) for el in r]
        self.assertEqual(p1_run_elems[0], "tab")
        self.assertTrue(p1_run_elems[1].startswith("t: Tₙ(·)\u00A0"))
        self.assertEqual(p1_run_elems[2], "tab")

    def test_dik_long_symbol_dynamic_expansion(self) -> None:
        """Проверка динамического расширения P1 и P2 для длинного символа Tₙ(ω₀/ω)."""
        items_short = [
            ("ω₀", "частота среза, рад/с"),
            ("Tₙ(·)", "полином Чебышева n-го порядка"),
            ("n", "порядок фильтра"),
            ("ε", "параметр пульсаций"),
        ]
        items_long = [
            ("ω₀", "частота среза, рад/с"),
            ("Tₙ(ω₀/ω)", "полином Чебышева n-го порядка"),
            ("n", "порядок фильтра"),
            ("ε", "параметр пульсаций"),
        ]

        p1_short, p2_short = _calc_dik_where_tabs_dxa([it[0] for it in items_short], 12.0)
        p1_long, p2_long = _calc_dik_where_tabs_dxa([it[0] for it in items_long], 12.0)

        self.assertGreater(p1_long, p1_short)
        self.assertGreater(p2_long, p2_short)

        doc = create_document(StandardPreset.VKR_DIK_2018)
        add_explication(doc, items_long, font_pt=12.0)
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "dik_long.docx"
            doc.save(out_path)
            with zipfile.ZipFile(out_path, "r") as zf:
                doc_xml = etree.fromstring(zf.read("word/document.xml"))

        p0 = doc_xml.find(_qn("body")).findall(_qn("p"))[0]
        tabs = p0.find(f".//{_qn('tabs')}").findall(_qn("tab"))
        self.assertEqual(int(tabs[0].get(_qn("pos"))), p1_long)
        self.assertEqual(int(tabs[1].get(_qn("pos"))), p2_long)

    def test_dik_single_symbol(self) -> None:
        """Проверка блока «где» из одного символа (без падений max() на пустой последовательности)."""
        doc = create_document(StandardPreset.VKR_DIK_2018)
        ps = add_explication(doc, [("ω₀", "частота среза")], font_pt=12.0)
        self.assertEqual(len(ps), 1)

        p1, p2 = _calc_dik_where_tabs_dxa(["ω₀"], 12.0)
        self.assertGreater(p1, 0)
        self.assertGreater(p2, p1)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "dik_single.docx"
            doc.save(out_path)
            with zipfile.ZipFile(out_path, "r") as zf:
                doc_xml = etree.fromstring(zf.read("word/document.xml"))

        paras = doc_xml.find(_qn("body")).findall(_qn("p"))
        self.assertEqual(len(paras), 1)
        tabs = paras[0].find(f".//{_qn('tabs')}").findall(_qn("tab"))
        self.assertEqual(int(tabs[0].get(_qn("pos"))), p1)
        self.assertEqual(int(tabs[1].get(_qn("pos"))), p2)


class TestListAutoPunctuation(unittest.TestCase):
    """Пунктуация перечислений по трактовке п. 6.4.6 ГОСТ 7.32-2017."""

    def setUp(self) -> None:
        self.doc = create_document(StandardPreset.GOST_732_2017)

    def _texts(self, items, **kwargs):
        return [p.text for p in self.doc.add_dash_list(items, auto_punctuate=True, **kwargs)]

    def test_simple_items_use_comma(self) -> None:
        self.assertEqual(
            self._texts(["удаленный заказ", "виртуальная справочная служба", "виртуальный читальный зал"]),
            ["удаленный заказ,", "виртуальная справочная служба,", "виртуальный читальный зал."],
        )

    def test_any_inner_punctuation_switches_all_items_to_semicolon(self) -> None:
        for marked in ("фиксация времени (sojourn time)", "контроль, учет", "TCP — протокол", "термин «очередь»"):
            with self.subTest(marked=marked):
                self.assertEqual(
                    self._texts(["первый пункт", marked, "третий пункт"]),
                    ["первый пункт;", f"{marked};", "третий пункт."],
                )

    def test_numbers_hyphens_and_trailing_marks_are_not_inner_punctuation(self) -> None:
        self.assertEqual(
            self._texts(["отступ 1,25 см", "ГОСТ 7.32-2017", "XML-шаблон;"]),
            ["отступ 1,25 см,", "ГОСТ 7.32-2017,", "XML-шаблон."],
        )

    def test_auto_punctuate_is_on_by_default(self) -> None:
        texts = [p.text for p in self.doc.add_digit_list(["первый", "второй"])]
        self.assertEqual(texts, ["первый,", "второй."])

    def test_explicit_separator_overrides_auto(self) -> None:
        self.assertEqual(self._texts(["а", "б"], punct_separator=";"), ["а;", "б."])

    def test_multilevel_list_uses_semicolons_colons_and_final_period(self) -> None:
        paragraphs = self.doc.add_dash_list(
            [
                ListItem("в машиностроении", ["для очистки отливок", "для холодной штамповки"]),
                ListItem("в ремонте техники", ["устранение наслоений", "очистка каналов"]),
            ],
            auto_punctuate=True,
        )
        self.assertEqual(
            [p.text for p in paragraphs],
            [
                "в машиностроении:",
                "для очистки отливок;",
                "для холодной штамповки;",
                "в ремонте техники:",
                "устранение наслоений;",
                "очистка каналов.",
            ],
        )
        styles = [p.style.name for p in paragraphs]
        self.assertEqual(styles[0], ParagraphStyle.LIST_DASH.value)
        self.assertEqual(styles[1], ParagraphStyle.LIST_DIGIT.value)

        def num(p):
            np_ = p._p.find(f".//{_qn('numPr')}")
            return np_.find(_qn("ilvl")).get(_qn("val")), np_.find(_qn("numId")).get(_qn("val"))

        nums = [num(p) for p in paragraphs]
        self.assertEqual([n[0] for n in nums], ["0", "1", "1", "0", "1", "1"])
        # Родительский уровень — один numId, каждая вложенная группа перезапускается
        self.assertEqual(nums[0][1], nums[3][1])
        self.assertEqual(nums[1][1], nums[2][1])
        self.assertNotEqual(nums[1][1], nums[4][1])

    def test_nested_items_without_auto_punctuate_are_left_untouched(self) -> None:
        paragraphs = self.doc.add_letter_list(
            [ListItem("родитель", ["ребенок"], kind=ListKind.DASH)], auto_punctuate=False
        )
        self.assertEqual([p.text for p in paragraphs], ["родитель", "ребенок"])


if __name__ == "__main__":
    unittest.main()
