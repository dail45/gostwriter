# VKR (Dik 2018) Rules in GostWriter (`gostwriter`)

Use `StandardPreset.VKR_DIK_2018` **only when the user explicitly requests ВКР / дипломное проектирование / методическое пособие Д.И. Дика (2018)**.

## Geometry & Running Header

| Setting | Value (`StyleConfig.vkr`) |
| --- | --- |
| Page size | A4 (`210 x 297` mm) |
| Top margin | `25.0` mm |
| Bottom margin | `15.0` mm |
| Left margin | `25.0` mm |
| Right margin | `10.0` mm |
| Printable body width (`body_width_mm`) | `175.0` mm |
| Page numbering (`page_number_pos`) | `PageNumberPosition.TOP_WITH_CODE` (top header with document designation on the left + page number on the right) |
| Default `doc_code` | `"41287462.ДП26.101201109 81"` (override via `doc_code="..."`) |
| First page | Unnumbered (`different_first_page_header_footer = True`) |

## Key Visual Differences from GOST 7.32-2017

- **Headings H1**: centered (`h1_align_center = True`), uppercase (`h1_all_caps = True`), `first_line_cm = 0.0`.
- **Letter spacing**: `label_letter_spacing = True` -> `Т а б л и ц а 1 — ...`, `П р и м е ч а н и е — ...`.
- **Tables**: `table_header_bold = True`, `table_caption_align_to_table = True` (caption aligns flush with table left edge when narrower than body width), `table_continuation_italic = True`.
- **Notes & Examples**: `size_note_pt = 12.0`, `size_example_pt = 12.0`; `example_bold = True`, `example_italic = True` (`Пример —` bold+italic).
- **Code listings**: `code_shading_hex = "F7F7F7"`, `code_borders = True` (`Courier New` 10 pt inside subtle shaded bordered box).
- **Formulas & Explication**: `formula_space_before_pt = 6.0`, `formula_space_after_pt = 6.0`; `explication_start_cm = 0.0`, `tab_symbol = 1.3`, `tab_dash = 2.1`, `left_indent = 2.8`.
- **Footnotes**: `footnote_closing_paren = True` (superscript digit followed by `)` in the footnote block).
- **Appendices**: status `обязательное` / `рекомендуемое` / `справочное` is **italic**, appendix title is **ALL CAPS** (`appendix_title_all_caps = True`).

```python
doc = create_document(StandardPreset.VKR_DIK_2018, doc_code="12345.ДП26.101201109 81")
```
