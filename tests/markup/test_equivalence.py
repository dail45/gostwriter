"""GWML, фаза 6: побайтная XML-эквивалентность (mini и kitchen) с ручной сборкой add_*."""

from __future__ import annotations

from pathlib import Path

from gostwriter import (
    AppendixStatus,
    ListItem,
    ListKind,
    ParagraphStyle,
    Span,
    create_document,
    omml_frac,
    omml_rad,
    omml_run,
    omml_sub,
    omml_sup,
    presets,
)
from gostwriter.enums import CharacterStyle
from gostwriter.setup.styles import resolve_paragraph_style
from tests.golden.cases import make_png_bytes
from tests.golden.normalize import extract_parts

REPO_ROOT = Path(__file__).resolve().parents[2]


def _parts(doc, tmp_path: Path, name: str) -> dict[str, str]:
    out = tmp_path / f"{name}.docx"
    doc.save(out)
    return extract_parts(out.read_bytes())


def test_equivalence_mini(tmp_path: Path):
    """Кейс 1 (impl §8): содержимое scripts/mini_example.py со статичным PNG из assets/generated/fig_chart1.png."""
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

    assert _parts(marked, tmp_path, "mini_marked") == _parts(manual, tmp_path, "mini_manual")


def test_equivalence_kitchen(tmp_path: Path):
    """Кейс 2 (impl §8): подмножество build_kitchen_sink из tests/golden/cases.py (все основные элементы)."""
    img = tmp_path / "golden_pixel.png"
    img.write_bytes(make_png_bytes())

    f0 = omml_sub(omml_run("K"), omml_run("эф", style_italic=False)) + omml_run(" = ") + omml_frac(
        omml_sub(omml_run("T"), omml_run("0")), omml_sub(omml_run("T"), omml_run("1"))
    )
    f1 = omml_sup(omml_run("x"), omml_run("2")) + omml_run(" + ") + omml_rad(omml_run("y"))

    def custom_hook(doc):
        doc.add_text("Вставка из Python через <call/>.")

    # --- (a) ручная сборка через add_* ---
    manual = create_document(presets.gost_732_2017())
    manual.add_toc()
    manual.add_toc(levels="1-2", heading=None)

    manual.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)
    manual.add_text("Вводный абзац обычным текстом.")
    manual.add_heading("Заголовок вне оглавления", level=1, numbered=False, in_toc=False)
    for lvl in range(1, 10):
        manual.add_heading(f"Заголовок уровня {lvl}", level=lvl)
    manual.add_point("Пункт без заголовка с обычным текстом пункта.")

    manual.add_text("Абзац без отступа.", style=ParagraphStyle.NO_INDENT)
    manual.add_text("Абзац по центру.", align="center")
    p_rich = manual.add_text([
        "Обычный ",
        Span("жирный", bold=True),
        " ",
        Span("курсив", italic=True),
        " ",
        Span("подчёркнутый", underline=True),
        " ",
        Span("верхний", sup=True),
        Span("нижний", sub=True),
        " ",
        Span("шрифт", font_name="Arial", size_pt=11.5),
        " ",
        Span("код", style=CharacterStyle.INLINE_CODE),
        " ",
        Span("разреженный", style=CharacterStyle.LETTER_SPACED),
        " ",
        Span("термин", style=CharacterStyle.TERM_BOLD),
        " — диапазон 1–5.",
    ])
    manual.add_footnote(p_rich, "Сноска в конце абзаца.")

    p_mid = manual.add_text("Начало абзаца")
    manual.add_footnote(p_mid, "Сноска посреди текста (см. таблицу 1 и приложение А).")
    from gostwriter import add_rich_runs

    add_rich_runs(p_mid, " и продолжение со ссылкой на рисунок 1 и формулу (1).")

    manual.add_list(
        [
            "верхний без детей",
            ListItem(
                "верхний с детьми",
                [
                    "ребёнок цифровой 1",
                    ListItem("ребёнок с внуками", ["внук а", "внук б"], kind=ListKind.LETTER),
                    [Span("ребёнок", bold=True), " Span"],
                ],
            ),
            ListItem("тире-дети", ["тире 1", "тире 2"], kind=ListKind.DASH),
        ],
        kind=ListKind.DASH,
    )
    manual.add_letter_list(["буква раз", "буква два"])
    manual.add_digit_list(["цифра раз", "цифра два"])

    manual.add_table(
        [["Группа", "", "Итого"], ["Подгруппа 1", "Подгруппа 2", ""]],
        [["a", "b", "c"], ["d", "e", "f"]],
        [50.0, 50.0, 40.0],
        caption_num="1",
        caption_title="Многострочная шапка с объединением",
        header_merges=[(0, 0, 0, 1), (0, 2, 1, 2)],
        header_rows_count=2,
        double_split_after_col=1,
        no_inner_h=True,
        footer_notes=["Примечание 1 — первое.", [Span("Примечание 2", italic=True), " — второе."]],
        add_trailing_spacer=False,
    )
    manual.add_table(
        [["А", "Б"]],
        [["1", "2"]],
        [40.0, 40.0],
        continuation_label="Продолжение таблицы 1",
        unit_right="шт.",
        no_bottom_border=True,
    )

    manual.add_figure(
        img,
        "Рисунок с легендой и примечанием",
        number="1",
        width_mm=60.0,
        legend_runs=["1 — линия; ", Span("2", bold=True), " — точки"],
        note_text="Примечание к рисунку.",
    )

    manual.add_formula(
        f0,
        number_str="1",
        explication=[
            ("T0", "время ручной верстки отчета, мин"),
            ([Span("y", italic=True), Span("max", sub=True)], "максимальное значение"),
        ],
    )
    manual.add_formula(f1, number_str="2", punct=".")

    manual.add_note("Одиночное примечание.")
    manual.add_note(["Первое примечание.", "Второе примечание."])
    manual.add_example([Span("Пример "), Span("create_document()", style=CharacterStyle.INLINE_CODE)])
    manual.add_example(["Первый пример.", "Второй пример."])
    manual.add_code_block(["doc = create_document()", "", '  doc.save("report.docx")'], caption="Листинг 1 — Минимальный пример")

    def _callout(cell, raw_doc):
        st = resolve_paragraph_style(raw_doc, manual.config.elements.callout.title_style, manual.config)
        p1 = cell.add_paragraph(style=st)
        add_rich_runs(p1, ["Содержимое ", Span("выноски", bold=True), "."])
        p2 = cell.add_paragraph(style=st)
        add_rich_runs(p2, "Вторая строка выноски.")

    manual.add_callout_box("Заголовок выноски", _callout, width_mm=90.0)
    custom_hook(manual)

    manual.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False, in_toc=True)
    manual.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1, numbered=False, in_toc=True)
    manual.add_bibliography([
        "ГОСТ 7.32-2017. Отчет о научно-исследовательской работе.",
        [Span("ISO/IEC 29500-1:2016", italic=True), ". Office Open XML File Formats."],
    ])

    manual.add_appendix_heading("А", AppendixStatus.MANDATORY, "Заголовок приложения А")
    manual.add_text("Содержимое приложения А.")
    manual.add_table([["К"]], [["1"]], [60.0], caption_num="А.1")
    manual.add_appendix_heading("Б", AppendixStatus.RECOMMENDED, "Заголовок приложения Б")

    # --- (б) сборка через GWML ---
    marked = create_document(presets.gost_732_2017())
    marked.write(
        """
        <toc/>
        <toc levels=1-2 heading=none/>

        # ВВЕДЕНИЕ {unnumbered}

        Вводный абзац обычным текстом.

        # Заголовок вне оглавления {no-toc}

        # Заголовок уровня 1
        ## Заголовок уровня 2
        ### Заголовок уровня 3
        #### Заголовок уровня 4
        ##### Заголовок уровня 5
        ###### Заголовок уровня 6
        ####### Заголовок уровня 7
        ######## Заголовок уровня 8
        ######### Заголовок уровня 9

        <point>Пункт без заголовка с обычным текстом пункта.</point>

        <p style=no_indent>Абзац без отступа.</p>

        <p align=center>Абзац по центру.</p>

        Обычный **жирный** *курсив* <span underline>подчёркнутый</span> <sup>верхний</sup><sub>нижний</sub> <span font="Arial" size=11.5>шрифт</span> `код` <sp>разреженный</sp> <term>термин</term> -- диапазон 1--5.<fn>Сноска в конце абзаца.</fn>

        Начало абзаца<fn>Сноска посреди текста (см. таблицу <ref tab:main/> и приложение <ref app:a/>).</fn> и продолжение со ссылкой на рисунок <ref fig:main/> и формулу (<ref eq:k/>).

        - верхний без детей
        - верхний с детьми
          1) ребёнок цифровой 1
          2) ребёнок с внуками
            а) внук а
            б) внук б
          3) **ребёнок** Span
        - тире-дети
          - тире 1
          - тире 2

        а) буква раз
        б) буква два

        1) цифра раз
        2) цифра два

        <table id=tab:main title="Многострочная шапка с объединением" widths="50 50 40" repeat=2 split-after=1 no-inner-h spacer=no>
        Группа      | <           | Итого
        Подгруппа 1 | Подгруппа 2 | ^
        ===
        a | b | c
        d | e | f
        <notes>
        - Примечание 1 -- первое.
        - *Примечание 2* -- второе.
        </notes>
        </table>

        <table n=none widths="40 40" continuation="Продолжение таблицы 1" unit="шт." no-bottom-border>
        А | Б
        ===
        1 | 2
        </table>

        <figure id=fig:main src=@img width=60>
        Рисунок с легендой и примечанием
        <legend>1 -- линия; **2** -- точки</legend>
        <note>Примечание к рисунку.</note>
        </figure>

        <formula id=eq:k omml=@f0/>
        <where>
        T0               | время ручной верстки отчета, мин
        *y*<sub>max</sub> | максимальное значение
        </where>

        <formula id=eq:x omml=@f1 punct="."/>

        <note>Одиночное примечание.</note>

        <note>
        - Первое примечание.
        - Второе примечание.
        </note>

        <example>Пример `create_document()`</example>

        <example>
        - Первый пример.
        - Второй пример.
        </example>

        <code caption="Листинг 1 -- Минимальный пример">
        doc = create_document()

          doc.save("report.docx")
        </code>

        <callout title="Заголовок выноски" width=90>
        Содержимое **выноски**.

        Вторая строка выноски.
        </callout>

        <call fn=@hook/>

        # ЗАКЛЮЧЕНИЕ {unnumbered}

        # СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ {unnumbered}

        <sources>
        - ГОСТ 7.32-2017. Отчет о научно-исследовательской работе.
        - *ISO/IEC 29500-1:2016*. Office Open XML File Formats.
        </sources>

        <appendix id=app:a status=обязательное>Заголовок приложения А</appendix>

        Содержимое приложения А.

        <table widths="60">
        К
        ===
        1
        </table>

        <appendix status=рекомендуемое>Заголовок приложения Б</appendix>
        """,
        img=img,
        f0=f0,
        f1=f1,
        hook=custom_hook,
    )

    assert _parts(marked, tmp_path, "kitchen_marked") == _parts(manual, tmp_path, "kitchen_manual")
