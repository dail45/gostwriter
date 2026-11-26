# VKR (Dik 2018) Rules in GostWriter (`gostwriter`)

Use `presets.vkr_dik_2018(Basics(...))` (`create_document(StandardPreset.VKR_DIK_2018)`, `create_document("vkr")`) **only when the user explicitly requests ВКР / дипломное проектирование / методическое пособие Д.И. Дика (2018)**. The default for everything else is GOST 7.32-2017.

Values below are the ones built by `presets.vkr_dik_2018()` (verify with `python -m gostwriter.config dump vkr`). Paths are relative to a `DocConfig`.

## Geometry & Running Header

| Setting | Path in `DocConfig` | Value |
| --- | --- | --- |
| Page size | `page.width_mm` / `page.height_mm` | A4 (`210 x 297` mm) |
| Top / bottom margin | `page.margins.top_mm` / `bottom_mm` | `25.0` / `15.0` mm |
| Left / right margin | `page.margins.left_mm` / `right_mm` | `25.0` / `10.0` mm |
| Printable body width | `cfg.body_width_mm` (read-only) | `175.0` mm |
| Page numbering | `header_footer.page_number.where` | `"top"` (header: page number, with the document code below it) |
| Document code | `header_footer.doc_code.text` | `"41287462.ДП26.101201109 81"` (`DocCodeSpec`, `placement = "below_number"`); override: `cfg.header_footer.doc_code.text = "..."` |
| First page | `page.different_first_page` | `True` (unnumbered) |

## Key Visual Differences from GOST 7.32-2017

- **Headings H1** (`styles.heading_1`): centered (`para.align = "center"`), uppercase (`run.all_caps = True`), `para.first_line_cm = 0.0`.
- **Letter spacing**: `elements.table.caption.label_char_style = "letter_spaced"` and `elements.note.label_char_style = "letter_spaced"` -> `Т а б л и ц а 1 — ...`, `П р и м е ч а н и е — ...` (character style `letter_spaced`, `spacing_twips = 30`).
- **Tables**: `styles.table_header.run.bold = True`, `elements.table.caption_align_to_table = True` (caption aligns flush with table left edge when narrower than body width), `elements.table.continuation_italic = True`; `styles.table_caption.para.line_spacing = 1.5` (GOST: `1.0`).
- **Notes & Examples**: `styles.note.run.size_pt = 12.0`, `styles.example.run.size_pt = 12.0` (`basics.size_small_pt`); `styles.example.run.bold = True`, `styles.example.run.italic = True` (`Пример —` bold+italic).
- **Code listings** (`styles.code_block`): `para.shading = "F7F7F7"`, `para.borders` = thin gray box on all sides, `para.left_cm = para.right_cm = 0.35` (`Courier New` 10 pt inside a subtle shaded bordered box).
- **Formulas & Explication**: `styles.formula.para.space_before_pt = 6.0`, `space_after_pt = 6.0`; `elements.formula.explication.mode = "dik_dynamic"` (tab stops and hanging indent are computed per formula from the symbol widths, parameters in `elements.formula.explication.dik`), reference values `start_cm = 0.0`, `tab_symbol_cm = 1.3`, `tab_dash_cm = 2.1`, `left_cm = 2.8`; rows are `keep_with_next`.
- **Footnotes**: `elements.footnote.closing_paren = True` (superscript digit followed by `)` in the footnote block).
- **Appendices**: `elements.appendix.status_run` is italic (`обязательное` / `рекомендуемое` / `справочное`), `elements.appendix.title_upper = True` (title **ALL CAPS**), `styles.appendix.run.all_caps = True`.
- **Table of contents**: plain stepped left indents (`styles.toc_2.para.left_cm = 0.5`, `toc_3 = 1.0`, `toc_4 = 1.5`), no hanging indent.

```python
from gostwriter import Basics, create_document, presets

cfg = presets.vkr_dik_2018(Basics())
cfg.header_footer.doc_code.text = "12345.ДП26.101201109 81"
doc = create_document(cfg)
```

The same through TOML (`create_document("vkr_my.toml")`):

```toml
extends = "vkr"

[header_footer.doc_code]
text = "12345.ДП26.101201109 81"
```
