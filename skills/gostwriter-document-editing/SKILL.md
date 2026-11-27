---
name: gostwriter-document-editing
description: Safely open existing .docx or .dotx Word documents in Python using GostWriter (gostwriter), search headings/paragraphs/tables, insert new GOST-formatted blocks at any position, replace text or placeholders without losing formatting/formulas/footnotes, and convert arbitrary documents to any built-in or global user preset (default GOST 7.32-2017). Use whenever modifying or restyling an existing Word file.
---

# Non-Destructive Editing & Standard Conversion with GostWriter (`gostwriter`)

Use `open_document` and the positional editing API whenever modifying an existing `.docx` or filling a `.dotx` template. Never load with raw `docx.Document()` to append GOST blocks directly—that risks overwriting `word/numbering.xml` IDs or `word/footnotes.xml`.

Before picking a target preset, check available presets via `gostwriter-config presets --json` or `list_presets()` (see `gostwriter-preset-selector`), and pass the preset name as a plain string (e.g. `"gost_732_2017"`, `"vkr"`, or a global user preset name from `~/.gostwriter/presets/`). If the selected preset defines `instructions` or `templates` (e.g. `templates["title_page"]`), follow them strictly (explicit user request > preset `instructions` > general defaults).

## Two Safe Opening Modes

### Mode A: Surgical Editing (`apply_preset=False`, default)
Preserves existing margins, headers/footers, custom lists, existing footnotes, landscape sections, and borderless layout tables. Only injects missing `gostwriter` paragraph/character styles and conflict-free numbering IDs for newly inserted blocks.

```python
from gostwriter import open_document

doc = open_document("existing.docx")  # config=None -> "gost_732_2017" styles for new inserts, apply_preset=False
# The second argument (`config`) is a DocConfig, a preset name string (or StandardPreset), or a path to a TOML v2 file:
doc = open_document("existing.docx", "gost_732_2017")
```

### Mode B: Full Standardization (`apply_preset=True` or `convert_to_preset`)
Converts an arbitrary unstyled/messy document into the chosen preset (**`"gost_732_2017"`** by default, **`"vkr"`** when VKR Dik 2018 is requested, or any installed custom preset name) while keeping all text, tables, formulas, images, footnotes, and landscape page geometry intact.

```python
doc = open_document("draft.docx", "gost_732_2017", apply_preset=True, restyle_tables=True)
# OR convert later on an already opened document:
report = doc.convert_to_preset("gost_732_2017", restyle_tables=True)
print(report)  # ConversionReport(preset=..., sections_updated=..., headings_converted=..., ...)
```

The target standard is a **configuration**: `convert_to_preset(doc, config)` / `open_document(path, config, apply_preset=True)` take a `DocConfig`, a preset name / `StandardPreset`, or a `.toml` path. Customise the target in code instead of passing kwargs (there is no `doc_code=` / `dash=` / `toml_path=` any more):

```python
from gostwriter import Basics, presets

cfg = presets.vkr_dik_2018(Basics(dash="en"))              # only when VKR is explicitly requested
cfg.header_footer.doc_code.text = "12345.ДП26.101201109 81"   # document code of the VKR header
report = doc.convert_to_preset(cfg, restyle_tables=True)
# or from a file: doc.convert_to_preset("my_target.toml")   (TOML v2: extends = "gost_732_2017" + your differences)
```

What counts as a "heading" / "body paragraph" / "list style" during conversion (`РЕФЕРАТ` / `ВВЕДЕНИЕ` title sets, `Heading {n}` name templates, `List Bullet` -> `list_dash` map, ...) is configurable too: `cfg.elements.conversion`.

## 1. Search Anchors (`find_*`)

```python
p = doc.find_paragraph("текст якоря", regex=False, style=None, exact=False, in_tables=False, index=0, required=True)
ps = doc.find_paragraphs("метод", style=ParagraphStyle.NORMAL)
h = doc.find_heading("ВВЕДЕНИЕ", level=1, exact=False, regex=False, required=True)
tbl = doc.find_table(caption_query="Показатели", header_contains=None, index=0, required=True)
tbls = doc.find_tables(header_contains="Наименование")
```

## 2. Insert Anywhere (`insert_before`, `insert_after`, `insert_at_section_end`)

Any authoring helper (`add_text`, `add_heading`, `add_list*`, `add_table`, `add_figure`, `add_formula`, `add_note`, `add_code_block`, `add_appendix_heading`) works inside these context managers and automatically moves created elements to the exact anchor slot:

```python
# Insert right after a paragraph
with doc.insert_after(p):
    doc.add_digit_list(["Первый шаг", "Второй шаг"], auto_punctuate=True)
    doc.add_note("Пояснение к вставленному списку.")

# Replace a placeholder paragraph with a whole table or rich block
with doc.insert_before("{{RESULT_TABLE}}", replace_anchor=True):
    doc.add_table([["Показатель", "Значение"]], [["Точность", "98,4 %"]], [85.0, 80.0], caption_num="2", caption_title="Итоги")

# Append directly before the next same/higher-level heading in that section
with doc.insert_at_section_end("Аналитический обзор"):
    doc.add_text("Вывод по первому разделу.")
```

Single-call convenience helpers are also available:
- `doc.insert_text_before(anchor, content, style=None, **kwargs)`  (`style`: key / enum / Word name; `None` -> `cfg.elements.body_style`)
- `doc.insert_text_after(anchor, content, style=None, **kwargs)`
- `doc.insert_list_before(anchor, items, kind=ListKind.DIGIT, **kwargs)`
- `doc.insert_list_after(anchor, items, kind=ListKind.DIGIT, **kwargs)`
- `doc.remove_block(paragraph_or_table_or_list)`

## 3. Run-Preserving Text & Placeholder Replacement

Word often splits `{{PLACEHOLDER}}` across multiple XML `<w:r>` runs with mixed formatting. Use `fill_placeholders` and `replace_text` instead of assigning `p.text = ...` (which destroys runs, inline bold/italic, formulas, and footnotes):

```python
doc.fill_placeholders({"AUTHOR": "Иванов И.И.", "YEAR": "2026"})
doc.replace_text(r"версия\s+\d+\.\d+", "версия 2.0", regex=True, include_tables=True, include_headers_footers=True)
update_paragraph(p, ["Обновлённый абзац с ", Span("выделением", bold=True)], style=ParagraphStyle.NORMAL)
```

## 4. Table Editing Helpers

```python
from gostwriter import append_table_row, delete_table_row, insert_table_row, set_table_cell

tbl = doc.find_table(caption_query="Основные характеристики")
set_table_cell(tbl, 1, 2, "Обновлённый комментарий")
append_table_row(tbl, ["Потребление памяти", "42 МБ", "Пиковое значение"])
insert_table_row(tbl, 2, ["Задержка", "12 мс", "Среднее по выборке"])
delete_table_row(tbl, 3)
```

- Cloned data rows automatically strip `<w:tblHeader/>` if copied from row 0 and keep existing cell borders/widths intact.

## 5. What `convert_to_preset(...)` Preserves vs Normalizes

- **Preserves**: existing custom lists (`List Bullet` / non-library `numId`), all `<w:footnote>` entries (syncing the closing `)` per `cfg.elements.footnote.closing_paren`: GOST `False` vs VKR `True`), embedded images, OMML equations, landscape sections (`orientation == LANDSCAPE`), and **borderless layout tables** (even when `restyle_tables=True`!).
- **Normalizes**: margins & running headers/footers across all sections, built-in `Heading 1..9` / `Normal` / `List Bullet` / `List Number` styles mapped to `gostwriter` equivalents (`Реферат`/`Содержание` -> `HEADING_NO_TOC`, `Введение`/`Заключение` -> `HEADING_UNNUMBERED`), removes conflicting direct font/color/alignment overrides on body & heading runs while sparing `CharacterStyle` inline runs (like `Код (в тексте)`).

## Runnable Example

See [examples/edit_and_convert.py](examples/edit_and_convert.py) for an end-to-end verified script.
