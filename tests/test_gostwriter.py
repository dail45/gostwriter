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
    ListKind,
    NirAbstractData,
    NirTitlePageData,
    PageNumberPosition,
    ParagraphStyle,
    Span,
    StandardPreset,
    StyleConfig,
    SupervisorEntry,
    add_appendix_heading,
    add_bibliography,
    add_dash_list,
    add_digit_list,
    add_example,
    add_executors_list,
    add_formula,
    add_heading,
    add_letter_list,
    add_list,
    add_nested_digit_list,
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
from gostwriter.exporters.dotx_writer import WML_DOC_MAIN, WML_TEMPLATE_MAIN
from gostwriter.setup.xml_utils import W_NS


def _qn(local: str) -> str:
    return f"{{{W_NS}}}{local}"


class TestTask0DigitLists(unittest.TestCase):
    """Проверка Задачи 0: обычное цифровое (1,25 см) и вложенное цифровое (1,75 см) перечисления."""

    def test_both_digit_list_styles_and_numbering_exist(self) -> None:
        doc = create_document(StandardPreset.VKR_DIK_2018)
        raw = doc.raw_doc

        s_plain = raw.styles[ParagraphStyle.LIST_DIGIT.value]
        s_nested = raw.styles[ParagraphStyle.LIST_DIGIT_NESTED.value]

        self.assertAlmostEqual(s_plain.paragraph_format.first_line_indent.cm, 1.25, places=2)
        self.assertAlmostEqual(s_nested.paragraph_format.first_line_indent.cm, 1.75, places=2)

        doc.add_digit_list(["Первый", "Второй"])
        doc.add_nested_digit_list(["Вложенный 1", "Вложенный 2"])
        doc.add_digit_list(["Новый список"])

        numbering_el = raw.part.numbering_part.numbering_definitions._numbering
        num_ids = [el.get(_qn("numId")) for el in numbering_el.findall(_qn("num"))]
        self.assertEqual(len(num_ids), len(set(num_ids)), "Обнаружены дублирующиеся numId в numbering.xml")


class TestTask02DashConfig(unittest.TestCase):
    """Проверка Задачи 0.2: конфигурация тире (em/en dash) и загрузка из TOML."""

    def test_default_is_em_dash_and_toml_switching(self) -> None:
        default_cfg = StyleConfig()
        self.assertEqual(default_cfg.dash, DashStyle.EM_DASH)
        self.assertEqual(default_cfg.dash_char, "\u2014")

        with tempfile.TemporaryDirectory() as tmp:
            toml_file = Path(tmp) / "custom.toml"
            toml_file.write_text(
                '[general]\ndash = "en"\ndefault_preset = "gost_732_2017"\n',
                encoding="utf-8",
            )
            cfg = StyleConfig.from_toml(toml_file)
            self.assertEqual(cfg.dash, DashStyle.EN_DASH)
            self.assertEqual(cfg.dash_char, "\u2013")
            self.assertEqual(cfg.preset, StandardPreset.GOST_732_2017)

    def test_dash_propagates_to_bullets_notes_tables_and_explication(self) -> None:
        for dash_style, expected_char in ((DashStyle.EM_DASH, "\u2014"), (DashStyle.EN_DASH, "\u2013")):
            doc = create_document(StandardPreset.VKR_DIK_2018, dash=dash_style)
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
            self.assertIn(f"где\tx\t{expected_char}\tвеличина.", full_text)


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
        self.assertTrue(dash_ps[0].text.endswith(";"))
        self.assertTrue(dash_ps[1].text.endswith("."))

        # Проверка защиты от запрещённых букв (ё, з, й, о, ч, ъ, ы, ь) при >7 элементах
        letter_ps = add_list(doc, [f"элемент {i}" for i in range(1, 10)], kind=ListKind.LETTER)
        self.assertTrue(letter_ps[6].text.startswith("ж) "))
        self.assertTrue(letter_ps[7].text.startswith("и) "))
        self.assertTrue(letter_ps[8].text.startswith("к) "))

        bib_ps = add_bibliography(doc, ["Источник 1"])
        self.assertEqual(bib_ps[0].style.name, ParagraphStyle.BIBLIOGRAPHY.value)

    def test_quick_styles_count_and_dynamic_formula_tabs(self) -> None:
        doc_vkr = create_document(StandardPreset.VKR_DIK_2018)
        doc_gost = create_document(StandardPreset.GOST_732_2017)

        self.assertAlmostEqual(doc_vkr.config.body_width_mm, 175.0)
        self.assertAlmostEqual(doc_gost.config.body_width_mm, 165.0)

        quick_styles = [s for s in doc_gost.raw_doc.styles if s.quick_style]
        self.assertEqual(len(quick_styles), 37)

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
        self.assertEqual(doc.config.page_number_pos, PageNumberPosition.BOTTOM_CENTER)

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
                build_dotx_template(out_path, preset=preset)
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
            build_dotx_template(dotx_path, preset=StandardPreset.GOST_732_2017)

            doc = open_document(dotx_path, preset=StandardPreset.GOST_732_2017)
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

            doc = open_document(src_path, preset=StandardPreset.GOST_732_2017, apply_preset=False)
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
            doc.add_digit_list(["Шаг 1", "Шаг 2"])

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
        doc = create_document(StandardPreset.VKR_DIK_2018, doc_code="{{DOC_CODE}}")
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
                preset=StandardPreset.GOST_732_2017,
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
            rep_vkr = doc.convert_to_preset(StandardPreset.VKR_DIK_2018, doc_code="99999.ДП26")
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


if __name__ == "__main__":
    unittest.main()
