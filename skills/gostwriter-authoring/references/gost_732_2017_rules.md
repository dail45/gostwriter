# GOST 7.32-2017 (NIR Report) Rules in GostWriter (`gostwriter`)

`StandardPreset.GOST_732_2017` is the **default standard** for all general scientific, technical, and NIR reports.

## Geometry & Page Numbers

| Setting | Value (`StyleConfig.gost_732_2017`) |
| --- | --- |
| Page size | A4 (`210 x 297` mm) |
| Top margin | `20.0` mm |
| Bottom margin | `20.0` mm |
| Left margin | `30.0` mm |
| Right margin | `15.0` mm (`10.0` mm if `amendment_right_10mm=True`) |
| Printable body width (`body_width_mm`) | `165.0` mm (`170.0` mm with amendment) |
| Page numbering (`page_number_pos`) | `PageNumberPosition.BOTTOM_CENTER` (footer, 14 pt TNR, no dots/dashes) |
| First page (`different_first_page_header_footer`) | `True` (title page unnumbered, counted as page 1) |
| Document code in header (`doc_code`) | `""` (empty — no running header text) |

## Typography & Styles

- **Body text**: `Times New Roman`, `14.0` pt, `1.5` line spacing, justified (`BOTH`), first-line indent `1.25` cm, automatic hyphenation (`auto_hyphenation=True`).
- **Level 1 headings (`HEADING_1`, `HEADING_UNNUMBERED`, `HEADING_NO_TOC`)**:
  - `h1_all_caps = False`, `h1_align_center = False`, `h1_first_line_cm = 1.25`.
  - Structural headings (`ВВЕДЕНИЕ`, `ЗАКЛЮЧЕНИЕ`, `РЕФЕРАТ`, etc.) are uppercase **only because their title string is written uppercase**, aligned from the `1.25` cm indent (not centered!).
  - Numbered section headings start on a new page (`page_break_before=True`), left-aligned from `1.25` cm indent, bold, sentence case, no trailing dot.
- **Tables**:
  - `label_letter_spacing = False` (`Таблица 1 — Название` without character spacing).
  - `table_header_bold = False`, `table_caption_align_to_table = False` (aligned to `1.25` cm / text edge per config), `table_continuation_italic = False`.
  - `size_table_pt = 12.0` (10–12 pt allowed).
- **Formulas & Explication**:
  - `formula_space_before_pt = 14.0`, `formula_space_after_pt = 14.0` (equivalent to 1 blank line spacing above/below).
  - Explication `где`: `explication_start_cm = 1.25`, `tab_symbol = 2.3`, `tab_dash = 3.8`, `left_indent = 4.5`.
- **Notes, Examples, Code, Footnotes, Appendices**:
  - `size_note_pt = 14.0`, `size_example_pt = 14.0` (same size as body text).
  - `label_letter_spacing = False`, `example_bold = False`, `example_italic = False`.
  - `code_shading_hex = None`, `code_borders = False` (no decorative gray box around listings).
  - `footnote_closing_paren = False` (footnote numbers appear as plain superscript without `)`).
  - `appendix_title_all_caps = False` (status `обязательное` / `рекомендуемое` / `справочное` in upright bold; title in sentence case bold).
  - `toc_hanging_indent = True`, `toc_extra_indent_chars = True`.

## Required Order of NIR Structural Elements (`nir_elements.py`)

1. Title page: `add_nir_title_page(doc, NirTitlePageData(...))`
2. Executors list: `add_executors_list(doc, [ExecutorGroup(...), ...])` (`in_toc=False`)
3. Abstract: `add_nir_abstract(doc, NirAbstractData(...))` (`in_toc=False`)
4. Contents: `doc.add_toc()` (`heading="СОДЕРЖАНИЕ"`, `in_toc=False`)
5. Terms & Definitions (if applicable): `add_nir_terms(doc, items)` (`in_toc=True`)
6. Abbreviations & Symbols (if applicable): `add_nir_abbreviations(doc, items)` or `add_nir_combined_terms_and_abbreviations(doc, terms, abbrs)` (`in_toc=True`)
7. Introduction: `doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)`
8. Main sections: `doc.add_heading("1 ...", level=1)`, subsections `level=2..4`
9. Conclusion: `doc.add_heading("ЗАКЛЮЧЕНИЕ", level=1, numbered=False, in_toc=True)`
10. Bibliography: `doc.add_heading("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", level=1, numbered=False, in_toc=True)` + `doc.add_bibliography([...])`
11. Appendices: `doc.add_appendix_heading("А", AppendixStatus.MANDATORY, "Название")` (using `validate_appendix_code`, excludes Russian `Ё, З, Й, О, Ч, Ъ, Ы, Ь` and Latin `I, O`).
