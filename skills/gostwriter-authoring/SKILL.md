---
name: gostwriter-authoring
description: Create properly formatted Word (.docx) documents in Python using the GostWriter (gostwriter) library, automatically choosing among built-in (GOST 7.32-2017 default, VKR Dik 2018) and global user presets. Use whenever writing Python scripts to generate NIR reports, explanatory notes, coursework, or VKR documents.
---

# Authoring Word Documents with GostWriter (`gostwriter`)

Write clean Python scripts using GostWriter (`gostwriter`) to build structured `.docx` documents programmatically without manually fighting OOXML, style IDs, margins, or numbering.

## Authoring Approach (CRITICAL — `.py` with Plain `"""` GWML First)

- **Priority / Default workflow:** write a **Python `.py` script** combining direct Python calls for structural elements with **plain `"""..."""` GWML strings** for document text and numbered content:
  1. **Structural / data blocks & helpers -> call Python functions directly:** use `add_nir_title_page(...)`, `add_executors_list(...)`, `add_nir_abstract(...)`, `doc.add_toc()`, `add_nir_terms(...)`, `add_nir_abbreviations(...)`, custom Python functions, and loops directly in Python. **Never** wrap them in GWML tags like `<title-page data=@tp/>`, `<executors data=@execs/>`, `<abstract data=@abstract/>`, `<terms data=@terms/>`, `<abbreviations data=@abbrs/>`, `<toc/>`, or `<call fn=@fn/>` inside `.py` scripts (those tags are for standalone `.gw` files).
  2. **Body text & numbered blocks -> plain `"""..."""` GWML strings ONLY (NO format strings):** call `doc.write("""...""", ...)` with **ordinary triple-quoted `str` literals only** — **NEVER** `f"""..."""`, **NEVER** `t"""..."""` (t-strings), and **NEVER** `.format()` (`{...}` collides with `{unnumbered}`, `{no-toc}`, and `{{PLACEHOLDER}}`). Keep `@name` kwargs only when an inline numbered GWML block needs a Python object for `<ref .../>` auto-numbering (`omml=@k_expr`, `src=@chart`), or pass a string path `src="chart.png"`.
- **Why `.py` + plain `doc.write("""...""")` is preferred over raw `doc.add_*()` chains for body content:**
  - Table header/body merges use visual `<` / `^` markers instead of index tuples, and `widths="* 25 25"` auto-fills `body_width_mm`.
  - Auto-numbering (`table`, `figure`, `formula`, `appendix`) and forward/backward `<ref id/>` links work automatically (`cfg.elements.markup.numbering` = `"continuous"` or `"by_section"`).
  - Inline `**bold**`, `*italic*`, `` `code` ``, `<sup>`, `<sub>`, `<fn>footnote</fn>`, and typographic ` -- ` / `1--5` dashes stay readable inside prose.
- **When to use alternatives:** use raw `doc.add_*()` calls for programmatic table/list loops or positional editing (`open_document` / `insert_before` in `gostwriter-document-editing`), and standalone `.gw` files (`gostwriter build report.gw`) when a document is pure markup with no Python code.
- Full GWML tag and inline syntax reference: **Markup (GWML)** section in [references/api_reference.md](references/api_reference.md).

## Preset Discovery & Standard Selection (CRITICAL)

- **Never assume only two presets exist.** Before choosing `config`, inspect all installed presets (built-in + global user presets in `~/.gostwriter/presets/`) via `gostwriter-config presets --json` or `list_presets()` (see `gostwriter-preset-selector`):
  - Match the user's request against `name`, `title`, `description`, `when_to_use`, and `aliases` (if a user preset matches a requested university/organization, prefer it over generic `"vkr"` / `"gost_732_2017"`).
  - If the user explicitly asks for ВКР / диплом / методика Д.И. Дика and no specific user preset matches -> use `"vkr"`.
  - Otherwise default to **GOST 7.32-2017** (`"gost_732_2017"`).
- **Follow preset `instructions` & `templates` (if present):** `gostwriter-config presets --json` (and `preset show <name> --json` / `get_preset_info`) returns `instructions` and `templates` (such as `templates["title_page"]`). Follow `instructions` strictly (e.g. skip appendices, add required sections, apply custom styles by key), and adapt `templates["title_page"]` with the user's real details (topic, author, group, supervisor, year) instead of inventing a title page layout from scratch. Precedence: **explicit user request > preset `instructions` > general defaults**.
- **Pass preset names as plain strings** (`create_document("gost_732_2017")`, `create_document("my_uni")`) — no `StandardPreset` enum needed (`StandardPreset` remains for backward compatibility only). `create_document()` / `open_document(path)` / `build_dotx_template(out)` with no config default to `"gost_732_2017"`. A `config.toml` in the working directory is **never** picked up implicitly.
- If the user wants to define a new reusable standard preset, follow `gostwriter-preset-creator`.
- Anything about the look of the document (margins, dash, fonts, a style, a label text, list punctuation) is **configuration**, not code: build a `DocConfig` and pass it to `create_document(cfg)`:
  ```python
  from gostwriter import Basics, create_document, get_preset, presets

  # GOST Amendment (right margin 10 mm instead of 15 mm) and en-dash
  cfg = presets.gost_732_2017(Basics(dash="en"), amendment_right_10mm=True)
  # Or by string name for any built-in or global custom preset:
  # cfg = get_preset("my_uni", Basics(dash="en"))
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
cfg.elements.note.style = "quote"                      # <note> / add_note() now use the new style
cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"                # label texts live in cfg.elements.*
cfg.elements.lists.punctuation.auto = False            # no automatic list punctuation
cfg.elements.markup.numbering = "by_section"           # "continuous" (1, 2) or "by_section" (1.1, 2.1)
cfg.page.margins.left_mm = 25.0
cfg.validate()                                         # dangling style keys / base cycles -> ConfigError
doc = create_document(cfg)
doc.write('<p style=quote>Абзац в своём стиле.</p>')
```

- `ParagraphStyleDef`, `RunProps`, `ParaProps` are importable from `gostwriter`. `cfg.with_basics(size_body_pt=12)` rebuilds the preset with new base values and keeps all your edits.
- VKR document code: `cfg = presets.vkr_dik_2018(); cfg.header_footer.doc_code.text = "12345.ДП26"`.
- Validate / dump files from the shell: `gostwriter-config validate my.toml`, `gostwriter-config dump gost_732_2017 -o resolved.toml`.

## Quick Start Skeleton (`.py` + Plain `"""` GWML, GOST 7.32-2017)

```python
from pathlib import Path
from gostwriter import create_document, omml_frac, omml_run

doc = create_document("gost_732_2017")
doc.add_toc()

formula_xml = omml_run("K = ") + omml_frac(omml_run("A"), omml_run("B"))

doc.write(
    """
    # ВВЕДЕНИЕ {unnumbered}

    Текст введения с автоматическим абзацным отступом 1,25 см.<fn>Сноска к введению.</fn>

    # Аналитический обзор

    ## Постановка задачи

    Модуль `core.py` реализует **расчёт** показателей (таблица <ref tab:kpi/>, формула (<ref eq:k/>)).

    - первый элемент перечисления
    - второй элемент:
      1) вложенный шаг 1
      2) вложенный шаг 2

    <table id=tab:kpi title="Основные показатели" widths="* 40 40" align="l c c">
    Показатель | До  | После
    ===
    Время, с   | 4,2 | 1,8
    </table>

    <formula id=eq:k omml=@k_expr/>
    <where>
    *A* | целевой показатель
    *B* | базовое значение
    </where>

    # ЗАКЛЮЧЕНИЕ {unnumbered}

    Основные результаты представлены в приложении <ref app:a/>.

    # СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ {unnumbered}

    <sources>
    - ГОСТ 7.32-2017. Отчет о научно-исследовательской работе. -- М. : Стандартинформ, 2017. -- 28 с.
    </sources>

    <appendix id=app:a status=справочное>Дополнительные материалы</appendix>

    Текст приложения.
    """,
    k_expr=formula_xml,
)

out = doc.save(Path("report_gost.docx"))
# Optional on Windows with MS Word installed (updates TOC & page numbers):
# from gostwriter import update_and_export_pdf
# update_and_export_pdf(out, out.with_suffix(".pdf"))
```

## Critical Script Rules & Pitfalls

1. **Table Widths & Structure (`<table>` / `add_table`)**:
   - In GWML `<table>`, `widths` is required (`widths="* 25 25"` auto-computes `*` from `doc.config.body_width_mm`); sum MUST NOT exceed `doc.config.body_width_mm` (`165.0` mm for GOST 7.32-2017; `175.0` mm for VKR; `170.0` mm if `amendment_right_10mm=True`).
   - Use `<` to merge left and `^` to merge up in both header and body; `===` separates header from body (omit `===` only when passing `rows=@data`).
   - If using `add_table(...)` directly in Python loops: `headers` is a **list of header rows** (`Sequence[Sequence]`), and captions use `caption_num="1"`, `caption_title="..."` (never `caption=`).

2. **Paragraph & Heading Discipline**:
   - **Never** insert empty paragraphs (`doc.add_text("")`) as vertical spacers before headings, lists, or tables (forbidden by GOST). Vertical spacing lives in style definitions.
   - **Never** end headings (`#`..`#########`, `{unnumbered}`, `{no-toc}`, or `<point>`) with a period `.` (except sentences inside `<point>` / `add_point`).
   - **Never** type section/point numbers manually inside `#`..`#########` or `<point>` (`add_point`) — Word applies multilevel numbering automatically. `<point>` inherits 3rd-level numbering (`ilvl=2` -> `X.Y.Z` via `base="heading_3"`), so use it only **under a `##` level-2 subsection**, always with **at least two `<point>` blocks** (by GOST 7.32-2017 cl. 6.4.3 a lone point is unnumbered: use a normal paragraph instead).
   - In GWML, `{unnumbered}` puts a heading into the TOC without a number (`ВВЕДЕНИЕ`, `ЗАКЛЮЧЕНИЕ`, `СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ`); `{no-toc}` omits both number and TOC entry. Structural blocks (`add_nir_title_page`, `add_executors_list`, `add_nir_abstract`, `doc.add_toc`, `add_nir_terms`, `add_nir_abbreviations`) are called directly in Python before `doc.write(...)`.

3. **Lists & Alphabets**:
   - GWML markers `- `, `а) `, `1) ` (2+ spaces for nested levels; mixed kinds allowed) map directly to `add_dash_list`, `add_letter_list`, `add_digit_list`, and `<sources>` maps to `add_bibliography`. Do not end list items with `,`/`;`/`.` — `elements.lists.punctuation` punctuates them automatically.
   - Never construct list prefixes manually as plain text paragraphs.
   - Letter lists (`strict_gost_letters=True` by default) automatically skip Russian letters forbidden by GOST 7.32-2017 clause 6.4.6 (`ё, з, й, о, ч, ъ, ы, ь`) via native Word numbering, and switch to decimal numbering if the list exceeds 25 items.

4. **Formulas, Figures, Notes, Footnotes, Appendices**:
   - `<formula id=eq:1 omml=@expr/>` + `<where>` wraps `<m:oMath>`, appends auto-punctuation before `где ...`, and tab-aligns `symbol — meaning`.
   - `<figure id=fig:1 src=@chart width=140>Схема алгоритма</figure>` accepts a path, `matplotlib.figure.Figure`, or `callable(path)` and renders `Рисунок 1 — Схема алгоритма` using `doc.config.dash_char`.
   - `<fn>Пояснение сноски</fn>` inside paragraphs (`обычный`, `<p>`, `<point>`) places the footnote mark at that exact spot (`cfg.elements.footnote.closing_paren` controls `)`).
   - `<appendix id=app:a status=обязательное>...</appendix>` (optional `code=А`; auto-assigned via `gost_appendix_code` if omitted) excludes `Ё, З, Й, О, Ч, Ъ, Ы, Ь` and Latin `I, O`. Objects inside an appendix are numbered `А.1`, `А.2`, ...

5. **Dash Rules**:
   - Never hardcode raw `--` into output text or `add_*` captions. In GWML `doc.write(...)`, ` -- ` (with spaces) automatically renders `doc.config.dash_char` (`—` by default) and `1--5` renders `doc.config.range_dash_char` (`–`) when `typographic_dash=True` (`\--` escapes a literal `--`).
   - In direct Python `add_*` strings, interpolate `doc.config.dash_char` / `doc.config.range_dash_char`. The em/en choice belongs in `Basics(dash="em" | "en")` (or `[basics] dash = "–"` in TOML).

## References & Runnable Examples

- GOST 7.32-2017 normative rules and defaults: [references/gost_732_2017_rules.md](references/gost_732_2017_rules.md)
- VKR (Dik 2018) rules (only when explicitly requested): [references/vkr_rules.md](references/vkr_rules.md)
- Complete verified API & GWML cheat sheet: [references/api_reference.md](references/api_reference.md)
- End-to-end runnable GOST report generator (`.py` + `"""` GWML): [examples/create_gost_report.py](examples/create_gost_report.py)
- Minimal GWML single-page example: [scripts/mini_example_gwml.py](../../scripts/mini_example_gwml.py)
