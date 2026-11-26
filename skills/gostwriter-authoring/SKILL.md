---
name: gostwriter-authoring
description: Create properly formatted Word (.docx) documents in Python using the GostWriter (gostwriter) library, strictly following GOST 7.32-2017 by default or VKR (Dik 2018) when explicitly requested. Use whenever writing Python scripts to generate NIR reports, explanatory notes, coursework, or VKR documents.
---

# Authoring Word Documents with GostWriter (`gostwriter`)

Write clean Python scripts using GostWriter (`gostwriter`) to build structured `.docx` documents programmatically without manually fighting OOXML, style IDs, margins, or numbering.

> **Tip (GWML markup):** For document body text (headings, lists, merged tables, figures, formulas, cross-references), it is usually cleaner to write multiline GWML markup via `doc.write("""...""", chart=fig)` or standalone `.gw` files (`gostwriter.render("report.gw", "out.docx")` / `gostwriter build report.gw`) instead of long chains of `doc.add_*()` calls. See the **Markup (GWML)** section in [references/api_reference.md](references/api_reference.md).

## Default Standard Selection (CRITICAL)

- **Always default to GOST 7.32-2017** (`StandardPreset.GOST_732_2017`) unless the user explicitly mentions **ВКР**, **диплом**, **методика Дика / Д.И. Дик**, or **VKR**.
- `create_document()` / `open_document(path)` / `build_dotx_template(out)` with no config already mean GOST 7.32-2017, but pass the preset explicitly in scripts: `create_document(StandardPreset.GOST_732_2017)`. A `config.toml` in the working directory is **never** picked up implicitly.
- Anything about the look of the document (margins, dash, fonts, a style, a label text, list punctuation) is **configuration**, not code: build a `DocConfig` and pass it to `create_document(cfg)`:
  ```python
  from gostwriter import Basics, create_document, presets

  # GOST Amendment (right margin 10 mm instead of 15 mm) and en-dash
  cfg = presets.gost_732_2017(Basics(dash="en"), amendment_right_10mm=True)
  doc = create_document(cfg)
  ```
- A TOML v2 file (`extends = "gost_732_2017"` + only your differences) is accepted wherever a config is: `create_document("config.toml")` or `cfg = load_config("config.toml")`. Details: [references/api_reference.md](references/api_reference.md) (section *Config API*).
- The removed pre-v2 API (`create_document(preset, toml_path=..., dash=..., amendment_right_10mm=...)`, `doc_code=` kwargs, `StyleConfig.gost_732_2017()`, flat fields like `cfg.font_body`, old `[typography]`/`[presets.*]` TOML) does not exist any more; never generate it.

## Tuning the Configuration (instead of hand-formatting)

```python
from gostwriter import ParaProps, ParagraphStyleDef, RunProps, create_document, presets

cfg = presets.gost_732_2017()
cfg.styles.update("heading_1", run={"size_pt": 16}, para={"page_break_before": False})   # any style by key or enum
cfg.styles.add("quote", ParagraphStyleDef(name="Цитата", style_id="GostQuote", base="normal",
               run=RunProps(italic=True), para=ParaProps(left_cm=2.0, first_line_cm=0.0)))
cfg.elements.note.style = "quote"                      # add_note() now uses the new style
cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"                # label texts live in cfg.elements.*
cfg.elements.lists.punctuation.auto = False            # no automatic list punctuation
cfg.page.margins.left_mm = 25.0
cfg.validate()                                         # dangling style keys / base cycles -> ConfigError
doc = create_document(cfg)
doc.add_text("Абзац в своём стиле.", style="quote")    # custom styles are used by key
```

- `ParagraphStyleDef`, `RunProps`, `ParaProps` are importable from `gostwriter`. `cfg.with_basics(size_body_pt=12)` rebuilds the preset with new base values and keeps all your edits.
- VKR document code: `cfg = presets.vkr_dik_2018(); cfg.header_footer.doc_code.text = "12345.ДП26"`.
- Validate / dump files from the shell: `python -m gostwriter.config validate my.toml`, `python -m gostwriter.config dump gost_732_2017 -o resolved.toml` (full list of keys and values).

## Quick Start Skeleton (GOST 7.32-2017)

```python
from pathlib import Path
from gostwriter import (
    AppendixStatus,
    ParagraphStyle,
    ListItem,
    Span,
    CharacterStyle,
    StandardPreset,
    create_document,
    omml_frac,
    omml_run,
    update_and_export_pdf,
)

doc = create_document(StandardPreset.GOST_732_2017)

# Structural elements before main body
doc.add_toc()
doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False)
doc.add_text("Текст введения с автоматическим абзацным отступом 1,25 см.")

# Numbered section & subsection (levels 1..9)
doc.add_heading("1 Аналитический обзор", level=1)
doc.add_heading("1.1 Постановка задачи", level=2)
doc.add_text(["Модуль ", Span("core.py", style=CharacterStyle.INLINE_CODE), " реализует расчёт."])

# Lists (use dedicated semantic helpers; numbering resets automatically)
# auto_punctuate=True by default: "," for simple items, ";" if multilevel or any item has punctuation, "." at the end.
# Pass auto_punctuate=False for hand-punctuated text.
doc.add_dash_list(["первый элемент", "второй элемент"])
doc.add_letter_list(["вариант а", "вариант б"])
# Multilevel list in ONE call via ListItem (children: extra 1.75 cm indent, "1)" by default)
doc.add_digit_list(["пункт 1", ListItem("пункт 2", ["подпункт 1", "подпункт 2"])])

# Save (calls footnotes finalize_blob automatically)
out = doc.save(Path("report_gost.docx"))
# Optional on Windows with MS Word installed (updates TOC & page numbers):
# update_and_export_pdf(out, out.with_suffix(".pdf"))
```

## Critical Script Rules & Pitfalls

1. **Nested `headers` in `add_table`**:
   `headers` is a **list of header rows** (`Sequence[Sequence]`), NOT a flat list of strings!
   ```python
   # Correct (single header row):
   doc.add_table(
       [["Параметр", "Значение"]],
       [["Точность", "99,5 %"]],
       [85.0, 80.0],
       caption_num="1",
       caption_title="Основные показатели",
   )
   ```
   - `sum(col_widths_mm)` MUST NOT exceed `doc.config.body_width_mm` (`165.0` mm for GOST 7.32-2017; `175.0` mm for VKR; `170.0` mm if `amendment_right_10mm=True`).
   - Do **not** use a nonexistent `caption=` kwarg; use `caption_num="1"` and `caption_title="..."`.
   - `header_rows_count=None` (default) repeats **all** header rows on every page; pass an int `N` to repeat only the first `N`.

2. **Paragraph & Heading Discipline**:
   - **Never** add empty `doc.add_text("")` paragraphs to insert blank vertical lines before headings, lists, or tables (forbidden by GOST). Vertical spacing lives in style definitions.
   - **Never** end headings (`level=1..9`, unnumbered, or points) with a period `.` (except the sentence inside `add_point`).
   - For GOST structural elements that must appear in the TOC without numbers (`ВВЕДЕНИЕ`, `ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ`, `ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ`, `ЗАКЛЮЧЕНИЕ`, `СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ`), pass `numbered=False, in_toc=True`.
   - For `РЕФЕРАТ`, `СПИСОК ИСПОЛНИТЕЛЕЙ`, and `СОДЕРЖАНИЕ`, pass `numbered=False, in_toc=False` (note: `add_toc()`, `add_nir_abstract()`, and `add_executors_list()` already default to `in_toc=False`).

3. **Lists & Alphabets**:
   - Prefer `doc.add_dash_list(...)`, `doc.add_letter_list(...)`, `doc.add_digit_list(...)` (use `level=1` for nested lists), `doc.add_bibliography(...)`, or `doc.add_list(items, ListKind.DIGIT, level=...)`.
   - Never construct list prefixes manually with `Normal` style when a list helper applies.
   - `add_letter_list(..., strict_gost_letters=True)` automatically skips Russian letters forbidden by GOST 7.32-2017 clause 6.4.6 (`ё, з, й, о, ч, ъ, ы, ь`) via native Word numbering (`startOverride`), and switches to decimal numbering (`1)`, `2)`, ...) if the list exceeds 25 items.

4. **Formulas, Figures, Notes, Footnotes, Appendices**:
   - `add_formula(omml_inner_xml, number_str="1", explication=[("x", "входной сигнал")])` automatically wraps `<m:oMath>`, adds trailing comma before `где ...`, and tab-aligns `where — meaning`.
   - `add_figure(img_path, "Схема алгоритма", number="1", width_mm=140.0)` inserts `Рисунок 1 — Схема алгоритма` using `doc.config.dash_char`.
   - `doc.add_footnote(p, "Пояснение сноски")` attaches a bottom-of-page footnote (`id` auto-incremented; parenthesis `)` is `cfg.elements.footnote.closing_paren`: omitted in GOST, present in VKR).
   - `doc.add_appendix_heading("А", AppendixStatus.MANDATORY, "Листинг программы")` formats a single Word-TOC-friendly paragraph with soft line breaks. Use `validate_appendix_code` / `gost_appendix_code` when generating letter codes dynamically (excludes `Ё, З, Й, О, Ч, Ъ, Ы, Ь` and Latin `I, O`).

5. **Dash Rules**:
   - Never hardcode `--` or `-` as a sentence/caption separator. Interpolate `doc.config.dash_char` (em-dash `—` by default) or let `add_table`, `add_figure`, `add_note`, `add_example`, `add_explication`, `add_nir_terms`, `add_nir_abbreviations` insert it automatically.
   - Numeric ranges without units (`1–14`, `[1]–[4]`) use `doc.config.range_dash_char` (en-dash `–`, `Basics.range_dash`).
   - The em/en choice is `Basics(dash="em" | "en")` (or `[basics] dash = "–"` in TOML); do not patch the dash after the fact.

## References & Runnable Example

- GOST 7.32-2017 normative rules and defaults: [references/gost_732_2017_rules.md](references/gost_732_2017_rules.md)
- VKR (Dik 2018) rules (only when explicitly requested): [references/vkr_rules.md](references/vkr_rules.md)
- Complete verified API cheat sheet: [references/api_reference.md](references/api_reference.md)
- End-to-end runnable GOST report generator: [examples/create_gost_report.py](examples/create_gost_report.py)
