# GOST 7.32-2017 (NIR Report) Rules in GostWriter (`gostwriter`)

GOST 7.32-2017 is the **default standard** for all general scientific, technical, and NIR reports: `create_document()` with no argument,
`create_document(StandardPreset.GOST_732_2017)` and `presets.gost_732_2017(Basics(...), amendment_right_10mm=False)` give the same configuration.

Values below are the ones built by `presets.gost_732_2017()` (verify any of them with `python -m gostwriter.config dump gost_732_2017`).
Paths are relative to a `DocConfig` (`cfg = presets.gost_732_2017()`); change them as shown in the last section.

## Geometry & Page Numbers

| Setting | Path in `DocConfig` | Value |
| --- | --- | --- |
| Page size | `page.width_mm` / `page.height_mm` | A4 (`210 x 297` mm) |
| Top / bottom margin | `page.margins.top_mm` / `bottom_mm` | `20.0` / `20.0` mm |
| Left margin | `page.margins.left_mm` | `30.0` mm |
| Right margin | `page.margins.right_mm` | `15.0` mm (`10.0` mm with `amendment_right_10mm=True`, option `[options] amendment_right_10mm = true` in TOML) |
| Printable body width | `cfg.body_width_mm` (read-only) | `165.0` mm (`170.0` mm with the amendment) |
| Page numbering | `header_footer.page_number` | `where = "bottom"`, style `header` (centered), `PAGE` field, 14 pt TNR, no dots/dashes |
| First page | `page.different_first_page` | `True` (title page unnumbered, counted as page 1) |
| Document code in header | `header_footer.doc_code` | `None` (no running header text) |

## Typography & Styles

- **Body text** (`basics`, `styles.normal`): `Times New Roman` (`basics.font_body`), `14.0` pt (`basics.size_body_pt`), `1.5` line spacing (`basics.line_spacing`), justified (`styles.normal.para.align = "justify"`), first-line indent `1.25` cm (`basics.first_line_cm`), automatic hyphenation (`word.auto_hyphenation = True`).
- **Level 1 headings** (`styles.heading_1`):
  - `run.all_caps = False`, `para.align = "left"`, `para.first_line_cm = 1.25`, `run.bold = True`, `para.page_break_before = True`, `para.space_after_pt = 12.0`.
  - Numbered section headings are sentence case, left-aligned from the `1.25` cm indent, bold, no trailing dot; titles of structural headings (`ВВЕДЕНИЕ`, `ЗАКЛЮЧЕНИЕ`, `РЕФЕРАТ`, ...) are written uppercase in the title string.
  - `styles.heading_unnumbered` / `styles.heading_no_toc` (used by `numbered=False`) are built independently of `heading_1`: `run.all_caps = True`, `para.align = "center"`, `para.first_line_cm = 0.0`, `para.page_break_before = True`. Adjust them if the report must keep structural headings left-aligned.
- **Tables**:
  - `elements.table.caption.label_char_style = None` (`Таблица 1 — Название` without character spacing).
  - `styles.table_header.run.bold = False`, `elements.table.caption_align_to_table = False`, `elements.table.continuation_italic = False`.
  - `styles.table_body.run.size_pt = 12.0` and `styles.table_header.run.size_pt = 12.0` (`basics.size_small_pt`; 10–12 pt allowed); `styles.table_caption.para.line_spacing = 1.0` (same for `styles.figure_caption`).
- **Formulas & Explication**:
  - `styles.formula.para.space_before_pt = 14.0`, `styles.formula.para.space_after_pt = 14.0` (equivalent to 1 blank line spacing above/below).
  - Explication `где` is built in `elements.formula.explication.mode = "tabs"`: `start_cm = 1.25`, `tab_symbol_cm = 2.3`, `tab_dash_cm = 3.8`, `left_cm = 4.5`. The actual tab stops / indents live in the style `styles.explication.para` (`left_cm = 4.5`, `first_line_cm = -3.25`, tabs at 2.3 / 3.8 / 4.5 cm).
- **Notes, Examples, Code, Footnotes, Appendices**:
  - `styles.note.run.size_pt = 14.0`, `styles.example.run.size_pt = 14.0` (same size as body text).
  - `elements.note.label_char_style = None`, `styles.example.run.bold = False`, `styles.example.run.italic = False`.
  - `styles.code_block.para.shading = None`, `styles.code_block.para.borders = None` (no decorative gray box around listings).
  - `elements.footnote.closing_paren = False` (footnote numbers appear as plain superscript without `)`).
  - `elements.appendix.title_upper = False` (title in sentence case bold); `elements.appendix.status_run` = bold, upright (`обязательное` / `рекомендуемое` / `справочное`).
  - Table of contents is hanging: `styles.toc_2.para` = `left_cm 1.25 / first_line_cm -0.75`, `toc_3` = `2.05 / -1.05`, `toc_4` = `2.85 / -1.35` (VKR uses plain left indents `0.5 / 1.0 / 1.5` cm instead).

## List Punctuation (cl. 6.4.6, `auto_punctuate=True` by default)

GOST only says "simple enumerations are separated by a comma, complex ones by a semicolon" and shows a final period in all examples. GostWriter applies this interpretation (defaults live in `cfg.elements.lists.punctuation`: `auto = True`, `sep_simple = ","`, `sep_complex = ";"`, `end = "."`, `before_children = ":"`, `complex_chars`):

- `;` between items if the list is multilevel (`ListItem` with `children`) **or** any item contains punctuation (`, ; : . ! ? … ( ) [ ] « » " — –`, a spaced ` - `); otherwise `,`.
- Not counted as punctuation: hyphens inside words (`XML-шаблон`), commas/dots/dashes between digits (`1,25`, `7.32`, `5–10`), the item's own trailing separator.
- An item with nested children ends with `:`; the last item of the whole list (deepest last child) ends with `.`.
- `punct_separator=";"` / `","` overrides the auto choice; `auto_punctuate=False` (or `cfg.elements.lists.punctuation.auto = False` for the whole document) keeps items verbatim (hand-punctuated text).
- Letter lists skip the forbidden letters (`cfg.elements.lists.letters.forbidden = "ёйзочьыъ"`) and switch to `1)` digits above `letters.max_items = 25`.

```python
doc.add_dash_list([
    ListItem("в машиностроении", ["для очистки отливок", "для холодной штамповки"]),
    ListItem("в ремонте техники", ["устранение наслоений", "очистка каналов"]),
], auto_punctuate=True)   # children default to ListKind.DIGIT «1)» (GOST example 4) = cfg.elements.lists.nested_default
```

## Adjusting the GOST Preset

```python
from gostwriter import Basics, create_document, presets

cfg = presets.gost_732_2017(Basics(size_body_pt=14, dash="em"), amendment_right_10mm=True)
cfg.styles.update("heading_1", para={"page_break_before": False})        # e.g. do not start each section on a new page
cfg.styles.update("table_body", run={"size_pt": 11})
cfg.elements.footnote.closing_paren = True
doc = create_document(cfg)
```

The same in a TOML file (`create_document("my_gost.toml")`, validate with `python -m gostwriter.config validate my_gost.toml`):

```toml
extends = "gost_732_2017"

[options]
amendment_right_10mm = true

[styles.heading_1.para]
page_break_before = false

[styles.table_body.run]
size_pt = 11

[elements.footnote]
closing_paren = true
```

## Required Order of NIR Structural Elements (`nir_elements.py`)

1. Title page: `add_nir_title_page(doc, NirTitlePageData(...))`
2. Executors list: `add_executors_list(doc, [ExecutorGroup(...), ...])` (`in_toc=False`)
3. Abstract: `add_nir_abstract(doc, NirAbstractData(...))` (`in_toc=False`)
4. Contents: `doc.add_toc()` (`cfg.elements.toc.heading = "СОДЕРЖАНИЕ"`, `in_toc=False`)
5. Terms & Definitions (if applicable): `add_nir_terms(doc, items)` (`in_toc=True`)
6. Abbreviations & Symbols (if applicable): `add_nir_abbreviations(doc, items)` or `add_nir_combined_terms_and_abbreviations(doc, terms, abbrs)` (`in_toc=True`)
7. Introduction: `doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)`
8. Main sections: `doc.add_heading("1 ...", level=1)`, subsections `level=2..4`
9. Conclusion: `doc.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False, in_toc=True)`
10. Bibliography: `doc.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1, numbered=False, in_toc=True)` + `doc.add_bibliography([...])`
11. Appendices: `doc.add_appendix_heading("А", AppendixStatus.MANDATORY, "Название")` (using `validate_appendix_code`, excludes Russian `Ё, З, Й, О, Ч, Ъ, Ы, Ь` and Latin `I, O`).
