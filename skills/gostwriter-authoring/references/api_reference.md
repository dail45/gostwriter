# GostWriter (`gostwriter`) Authoring API Reference

All symbols below are importable directly from `gostwriter` (config classes also from `gostwriter.config`).

## Document Lifecycle

Every function that takes a `config` accepts: a `DocConfig` (`StyleConfig` is an alias), a preset name / `StandardPreset`
(`"gost_732_2017"`, `"vkr"`, `StandardPreset.GOST_732_2017`, ...), a path to a TOML v2 file (`Path` or a `str` ending in `.toml`),
or `None` = **GOST 7.32-2017** (the default everywhere). `config.toml` in the working directory is never read implicitly.

```python
create_document(config=None) -> GostDocument
open_document(path, config=None, *, apply_preset=False, convert_builtin_styles=True,
              clear_direct_formatting=True, restyle_tables=False, update_headers=True) -> GostDocument
convert_to_preset(doc, config=StandardPreset.GOST_732_2017, *, convert_builtin_styles=True,
                  clear_direct_formatting=True, restyle_tables=False, update_headers=True) -> ConversionReport
                  # also doc.convert_to_preset(config, **kwargs)
build_dotx_template(out_path, config=None) -> Path
save_docx(doc, path) -> Path   # also doc.save("out.docx")
save_dotx(doc, path) -> Path   # also doc.save("out.dotx")
update_and_export_pdf(docx_path, pdf_path=None, *, timeout_sec=90) -> str      # MS Word COM, Windows only; returns the script output
verify_dotx_with_word(dotx_path, *, timeout_sec=60) -> str                   # MS Word COM, Windows only
doc.config -> DocConfig        # the config the document was built with
```

Removed (do not use): `preset=`, `toml_path=`, `**overrides` kwargs, `StyleConfig.gost_732_2017()/vkr()/for_preset()/from_toml()`,
old-format `config.toml` (`[general]`/`[typography]`/`[presets.*]`, `default_preset`), `doc_code=` kwargs. Use the Config API below.

## Config API

### Two ways to get a `DocConfig`

```python
from gostwriter import (
    Basics, PresetInfo, available_presets, dump_toml, get_preset, get_preset_info,
    list_presets, load_config, presets, refresh_presets, register_preset, user_presets_dir,
)

cfg = presets.gost_732_2017(Basics(dash="en"), amendment_right_10mm=True)   # builder for GOST 7.32-2017
cfg = presets.vkr_dik_2018(Basics())                                          # builder for VKR (Dik 2018)
cfg = get_preset("gost_732_2017")                    # by string name / alias ("gost", "vkr", "dik", or custom user preset)

def my_builder(basics=None, **opts):                 # in-memory runtime preset
    cfg = presets.gost_732_2017(basics)
    cfg.page.margins.left_mm = 25.0
    return cfg                                       # name/options/finalize are filled in by get_preset

register_preset("my_uni", my_builder, info={"title": "My Uni", "description": "...", "when_to_use": "..."})
available_presets()                                  # ['gost_732_2017', 'vkr', 'my_uni', ...]
list_presets(include_broken=False)                   # list[PresetInfo] across builtin, runtime & ~/.gostwriter/presets/
get_preset_info("gost")                              # PresetInfo(name='gost_732_2017', title=..., options=..., ...)
user_presets_dir()                                   # ~/.gostwriter/presets (or GOSTWRITER_PRESETS_DIR)
cfg = load_config("config.toml")                     # TOML v2 (see below); also accepts TOML text or a dict
text = dump_toml(cfg, "out.toml", diff_only=False)   # full dump, or only differences from the preset
```

Global custom preset `.py` files in `~/.gostwriter/presets/` (`GOSTWRITER_PRESETS_DIR`) declare a `PRESET = {"name": ..., "title": ..., "description": ..., "when_to_use": ..., "aliases": [...], "base": ..., "options": {...}, "instructions": [...], "inherit_instructions": False, "templates": {"title_page": "..."}}` header and `def build(basics=None, **opts) -> DocConfig`, and are managed via `gostwriter-config presets` / `gostwriter-config preset init|validate|add|show|remove` (also `install_preset_file`, `validate_preset_file`, `remove_preset_file`, `scaffold_preset_file` in `gostwriter.config`). Custom presets can also inherit formatting and instructions from other custom presets via `"base"` + `get_preset("<base>", basics)` + `"inherit_instructions": True`.

Other `DocConfig` members: `cfg.copy()` (deep copy), `cfg.validate()` (raises `ConfigError` with a dotted path),
`cfg.with_basics(**changes)` (rebuilds the preset with new `Basics` and re-applies all your edits; the original is untouched),
`cfg.name` (`"gost_732_2017"` / `"vkr"` / registered name), `cfg.options` (builder kwargs, e.g. `{"amendment_right_10mm": True}`),
`cfg.to_dict()` / `DocConfig.from_dict(d)`, derived read-only values `cfg.body_width_mm`, `body_width_dxa`, `center_tab_dxa`,
`first_line_dxa`, `nested_list_dxa`, `dash_char`, `range_dash_char`, `resolve_anchor("@body_width") -> dxa`.

### `DocConfig` fields

| Field | Type | Controls |
| --- | --- | --- |
| `basics` | `Basics` | Builder parameters (already expanded into styles/numbering/elements). Edit via `with_basics`. |
| `page` | `PageConfig` | `width_mm`, `height_mm`, `margins` (`top_mm`, `bottom_mm`, `left_mm`, `right_mm`, `gutter_mm`), `header_distance_mm`, `footer_distance_mm`, `different_first_page` |
| `header_footer` | `HeaderFooterSpec` | `page_number` (`where` `"top"`/`"bottom"`, `align` or `None`, `style`, `field_code`, `font`, `size_pt`); `doc_code` (`DocCodeSpec(text, style, placement, font, size_pt)` or `None`; written only when `where == "top"`) |
| `word` | `WordSettings` | `auto_hyphenation`, `hyphenation_zone_dxa`, `consecutive_hyphen_limit`, `update_fields_on_open`, `restart_footnotes` (`"each_page"`/`"each_section"`/`"continuous"`/`None`), `clean_quick_styles`, `default_tab` (cm or anchor) |
| `styles` | `StyleSheet` | ALL paragraph / character / table styles + `doc_defaults` |
| `numbering` | `dict[str, NumberingDef]` | Numbering schemes: keys `headings`, `headings_builtin`, `list_dash`, `list_alpha`, `list_digit`, `bibliography` (`abstract_id`, `multilevel`, `levels[]` of `NumberingLevel(fmt, text, start, suffix, align, left_dxa, first_line_dxa, font, style)`) |
| `elements` | `Elements` | How each `add_*` function uses styles and label texts (table below) |

### `Basics` (builder parameters; defaults = current library defaults)

| Field | Default | Notes |
| --- | --- | --- |
| `font_body` / `font_code` / `font_math` | `"Times New Roman"` / `"Courier New"` / `"Cambria Math"` | |
| `size_body_pt` / `size_small_pt` / `size_code_pt` | `14.0` / `12.0` / `10.0` | small = tables, footnotes, inline code, (VKR) notes and examples |
| `line_spacing` | `1.5` | body line spacing multiplier |
| `first_line_cm` / `nested_list_cm` | `1.25` / `1.75` | paragraph indent / nested list indent |
| `nested_list_mode` | `NestedListIndentMode.ZERO` | `"zero"` (GOST) or `"staircase"` |
| `dash` / `range_dash` | `DashStyle.EM_DASH` (`—`) / `DashStyle.EN_DASH` (`–`) | accept `"em"`, `"en"`, the char, or the enum |
| `language` | `"ru-RU"` | |

### `StyleSheet` (`cfg.styles`)

All methods accept a string key or an enum member (`ParagraphStyle.X`, `BuiltinParagraphStyle.X`, `CharacterStyle.X`);
a string that is not a key is also looked up by Word style `name` / `style_id`.

```python
sheet[key]                                   # ParagraphStyleDef | CharacterStyleDef | TableFormat;  key in sheet;  sheet.get(key, default)
sheet.update(key, *, run={...}, para={...}, **top)       # point edit; unknown field -> ConfigError
sheet.add(key, ParagraphStyleDef(...) | CharacterStyleDef(...) | TableFormat(...), *, replace=False)
sheet.derive(src, new_key, *, name, style_id, run=None, para=None, **changes)   # deep copy of src with changes
sheet.remove(key)                            # references from elements are NOT cleaned up -> run cfg.validate()
sheet.resolved(key)                          # definition merged through the `base` chain (debug only; XML is not written from it)
sheet.paragraph / sheet.character / sheet.table          # the underlying dicts
```

- `ParagraphStyleDef(name, style_id, base="normal", next=None, run=RunProps(), para=ParaProps(), numbering=NumberingRef | None, gallery=True, priority=99, hidden=False, unhide_when_used=False, builtin=False)`
- `CharacterStyleDef(name, style_id, base=None, run=RunProps(), gallery=True, priority=99)`
- `RunProps(font, size_pt, bold, italic, underline, all_caps, small_caps, color, spacing_twips, superscript, lang)`; `None` = do not write.
- `ParaProps(align, first_line_cm, left_cm, right_cm, space_before_pt, space_after_pt, line_spacing, line_rule, keep_next, keep_lines, page_break_before, widow_control, suppress_hyphens, contextual_spacing, outline_level, tabs=[Tab(kind, pos, leader)], borders={side: BorderLine}, shading)`; `first_line_cm < 0` = hanging; `Tab.pos` is cm or `"@body_width"`/`"@body_center"`/`"@first_line"`.
- `TableFormat(align, layout, borders=TableBorders(top, bottom, left, right, inside_h, inside_v), cell_margins=CellMargins(top, bottom, left, right), cell_valign, repeat_header, cant_split_rows)`.
- Setup writes every style "as is" (values of that definition, no merge by `base`); `None` fields are simply not written.
- Custom style usage: `cfg.styles.add("quote", ...)` then `doc.add_text("...", style="quote")` or `cfg.elements.note.style = "quote"`.

### Style keys (enum -> key)

| Key (`ParagraphStyle` member) | Word name |
| --- | --- |
| `normal` (`NORMAL`), `no_indent` (`NO_INDENT`) | Normal, Абзац без отступа |
| `heading_1`..`heading_9` (`HEADING_1`..`HEADING_9`) | Заголовок 1 (Раздел) .. Заголовок 9 (Уровень 9) |
| `point` (`POINT`), `heading_unnumbered` (`HEADING_UNNUMBERED`), `heading_no_toc` (`HEADING_NO_TOC`) | Пункт (без заголовка), Заголовок без номера, Заголовок вне оглавления |
| `list_dash` (`LIST_DASH`), `list_alpha` (`LIST_ALPHA`), `list_digit` (`LIST_DIGIT`), `bibliography` (`BIBLIOGRAPHY`) | Перечисление (дефис / буква / цифра), Список источников |
| `table_body` (`TABLE_BODY`), `table_header` (`TABLE_HEADER`), `table_caption` (`TABLE_CAPTION`) | Табличный, Табличный (шапка), Таблица (название) |
| `figure` (`FIGURE`), `figure_caption` (`FIGURE_CAPTION`) | Рисунок, Рисунок (подпись) |
| `formula` (`FORMULA`), `explication` (`EXPLICATION`) | Формула, Экспликация (где) |
| `note` (`NOTE`), `example` (`EXAMPLE`), `code_block` (`CODE_BLOCK`) | Примечание, Пример, Код (Листинг) |
| `appendix`, `appendix_num`, `appendix_status`, `appendix_title` (`APPENDIX*`) | Приложение, (номер), (статус), (заголовок) |
| `header` (`HEADER`) | Колонтитул |
| `builtin_heading_1`..`builtin_heading_9`, `toc_1`..`toc_4`, `footnote_text` (`BuiltinParagraphStyle`) | Word built-ins Heading 1..9, toc 1..4, Footnote Text (`builtin=True`: exist in the template, never created) |
| character: `inline_code`, `letter_spaced`, `term_bold` (`CharacterStyle.INLINE_CODE` / `LETTER_SPACED` / `TERM_BOLD`) | Код (в тексте), Разрядка 1.5 пт, Термин (полужирный) |
| table formats: `gost_table`, `callout`, `nir_approval`, `nir_supervisors`, `nir_executors` | Direct table formatting (borders, cell margins, alignment) |

### `cfg.elements` (what each element controls)

| Path | Used by | Controls |
| --- | --- | --- |
| `elements.body_style` | `add_text`, `add_point` | default paragraph style (`"normal"`) |
| `elements.headings` | `add_heading`, `add_point` | `levels` (style keys for levels 1..9), `unnumbered`, `no_toc`, `point`; `max_level` |
| `elements.lists` | `add_list`, `add_*_list`, `add_bibliography` | `dash` / `letter` / `digit` / `bibliography` (`ListKindSpec(style, numbering)`), `nested_default`, `punctuation` (`auto`, `sep_simple` `,`, `sep_complex` `;`, `end` `.`, `before_children` `:`, `complex_chars`, ...), `letters` (`alphabet`, `forbidden`, `max_items=25`, `overflow`, `strict`) |
| `elements.table` | `add_table` | `format` (table format key), `caption` (`CaptionSpec(style, label, label_char_style, after_label, after_label_no_title)`), `caption_align_to_table`, `caption_space_after_pt`, `continuation_*`, `unit_style`/`unit_format`, `header_style`, `body_style`, `footer_notes_style`, `default_col_align`, `nil_border`, `header_separator_border`, `footer_notes_border`, `double_split_line`, `trailing_spacer` |
| `elements.figure` | `add_figure` | `image_style`, `caption` (label `"Рисунок"`), `legend_style`, `legend_format`, `order` |
| `elements.formula` | `add_formula`, `add_explication` | `style`, `number_template`, `auto_punct`, `omml_font`, `omml_size_half_points`, `explication` (`ExplicationSpec`: `style`, `label` `"где"`, `mode` `"tabs"`/`"dik_dynamic"`, templates, punctuation, `start_cm`/`left_cm`/`tab_symbol_cm`/`tab_dash_cm`, `dik` = `DikLayout`) |
| `elements.note` / `elements.example` | `add_note` / `add_example` | `style`, `label_single`, `label_plural`, `label_char_style` (`"letter_spaced"` or `None`), `single_after_label`, `title_format`, `item_template`, `item_format`, `last_item_space_after_pt` |
| `elements.code` | `add_code_block` | `style`, `caption_style`, `caption_format`, `empty_line_text`, `keep_lines_together`, `trailing_spacer` |
| `elements.appendix` | `add_appendix_heading` | `style`, `label` `"ПРИЛОЖЕНИЕ"`, `code_template`, `status_template`, `label_run`, `status_run`, `title_run`, `title_upper` |
| `elements.toc` | `add_toc` | `heading` `"СОДЕРЖАНИЕ"`, `heading_style`, `paragraph_style`, `levels` `"1-4"`, `field_template`, `placeholder`, `font`, `size_pt`, `level_styles` |
| `elements.footnote` | `doc.add_footnote` | `text_style`, `font`, `size_pt`, `closing_paren`, `closing_paren_text`, `leading_space`, `mark_superscript` |
| `elements.callout` | `add_callout_box` | `format`, `title_style`, `title_run`, `title_space_after_pt`, `trailing_spacer` |
| `elements.nir` | `add_nir_*`, `add_executors_list` | `defaults`, `title_page`, `executors`, `abstract`, `terms` (headings, intros, templates, column fractions, spacings) |
| `elements.conversion` | `convert_to_preset` | recognition rules: `no_toc_h1_titles`, `unnumbered_h1_titles`, `heading_name_templates`, `list_style_map`, `restyle_*` |

`Spacer(style, space_before_pt, space_after_pt)` is the empty trailing paragraph after tables/listings/callouts (`None` = none).

### TOML v2

Table layout (schematic; a runnable example is in README.md and `config.toml`):

```text
extends = "gost_732_2017"       # required: preset name or alias; everything else is optional

[options]                       # builder kwargs, e.g. amendment_right_10mm = true
[basics]                        # Basics fields: size_body_pt = 14, dash = "–", ...
[page] / [page.margins]
[header_footer.page_number] / [header_footer.doc_code]
[word]
[styles.heading_1.run]          # edit ANY style (paragraph, character or table); key lookup order: paragraph, character, table
[styles.heading_1.para]
[styles.quote]                  # NEW key = new style; `name` and `style_id` required; type = "paragraph" (default) | "character" | "table"
[styles.doc_defaults]
[numbering.list_dash]  /  [[numbering.list_dash.levels]]    # `levels` replace the list entirely
[elements.table.caption]        # any cfg.elements field, nested
```

Example (VKR base, Arial 12 pt, page number bottom-right without a document code, custom formula tabs, one-level dash list):

```toml
extends = "vkr"

[basics]
font_body = "Arial"
size_body_pt = 12
nested_list_mode = "staircase"

[header_footer]
doc_code = "@none"                 # remove the document code

[header_footer.page_number]
where = "bottom"
align = "right"

[styles.formula.para]               # lists are replaced entirely
tabs = [
  { kind = "center", pos = "@body_center" },
  { kind = "right", pos = "@body_width" },
]

[[numbering.list_dash.levels]]      # levels replace the whole list of levels
fmt = "bullet"
text = "–"
left_dxa = 0
first_line_dxa = 709
```

- Load pipeline: `get_preset(extends, Basics(**basics), **options)` -> deep merge (tables merge, lists/scalars replace) -> strict parse -> `validate()`.
- **Strict keys**: an unknown key / bad type / dangling style key raises `ConfigError` with a dotted path (e.g. `elements.table.caption.lable`). Nothing is silently dropped.
- `"@none"` = `None` (TOML has no null); `"@delete"` as a dict-entry value (`styles.<key>`, `numbering.<key>`, `list_style_map` entries) removes that entry from the preset.
- CLI: `gostwriter-config dump <preset|file.toml> [--diff] [-o out.toml]`, `gostwriter-config validate file.toml`, `gostwriter-config presets [--json] [--all]`, `gostwriter-config preset init|validate|add|show|remove ...` (also `python -m gostwriter.config ...`).

## Enums

- `StandardPreset`: `GOST_732_2017` (`"gost_732_2017"`), `VKR_DIK_2018` (`"vkr"`); `StandardPreset.parse(...)`
- `DashStyle`: `EM_DASH` (`"—"`, default), `EN_DASH` (`"–"`)
- `PageNumberPosition`: `BOTTOM_CENTER`, `TOP_CENTER`, `TOP_WITH_CODE` (legacy enum; page numbering is now `cfg.header_footer.page_number.where/align` + `doc_code`)
- `ListKind`: `DASH`, `LETTER`, `DIGIT`, `BIBLIOGRAPHY`
- `NestedListIndentMode`: `ZERO` (`"zero"`, default), `STAIRCASE` (`"staircase"`)
- `AppendixStatus`: `MANDATORY` (`"обязательное"`), `RECOMMENDED` (`"рекомендуемое"`), `INFORMATIVE` (`"справочное"`)
- `CharacterStyle`: `INLINE_CODE`, `LETTER_SPACED`, `TERM_BOLD`
- `ParagraphStyle` (33 styles; each maps to a style key above):
  `NORMAL`, `NO_INDENT`,
  `HEADING_1`..`HEADING_9`, `POINT`, `HEADING_UNNUMBERED`, `HEADING_NO_TOC`,
  `LIST_DASH`, `LIST_ALPHA`, `LIST_DIGIT`, `BIBLIOGRAPHY`,
  `TABLE_BODY`, `TABLE_HEADER`, `TABLE_CAPTION`,
  `FIGURE`, `FIGURE_CAPTION`,
  `FORMULA`, `EXPLICATION`, `NOTE`, `EXAMPLE`, `CODE_BLOCK`,
  `APPENDIX`, `APPENDIX_NUM`, `APPENDIX_STATUS`, `APPENDIX_TITLE`, `HEADER`

## `Span` & Text Helpers (also methods on `GostDocument`)

```python
Span(text, style=None, bold=None, italic=None, underline=None,
     font_name=None, size_pt=None, sup=False, sub=False, spaced_twips=None, all_caps=None)

add_text(doc, content="", style=None, *, align=None,
         space_before_pt=None, space_after_pt=None, first_line_cm=None,
         left_indent_cm=None, right_indent_cm=None, line_spacing=None,
         keep_with_next=None, suppress_hyphens=None, num_id=None, ilvl=0)
# style: style key str, ParagraphStyle / BuiltinParagraphStyle member or Word style name; None -> cfg.elements.body_style

add_heading(doc, title, level=1, *, numbered=True, in_toc=True)   # level 1..len(cfg.elements.headings.levels)
add_point(doc, content)  # cfg.elements.headings.point
```

## Lists

```python
add_list(doc, items, kind=ListKind.DASH, *, level=0, auto_punctuate=None,
         punct_separator=None, punct_end=None, strict_gost_letters=None)
# items: str | Span-sequence | ListItem(content, children=[...], kind=ListKind.DIGIT)
# None defaults come from the config: auto_punctuate -> elements.lists.punctuation.auto (True),
#   punct_end -> punctuation.end ("."), strict_gost_letters -> elements.lists.letters.strict (True)
# punct_separator=None -> auto: ";" if multilevel or any item has punctuation, else ","
add_dash_list(doc, items, *, level=0, auto_punctuate=None, punct_separator=None)
add_letter_list(doc, items, *, level=0, auto_punctuate=None, strict_gost_letters=None, punct_separator=None)
add_digit_list(doc, items, *, level=0, auto_punctuate=None, punct_separator=None)   # level=0 (1.25 cm), level=1 (1.75 cm)
add_bibliography(doc, items, *, level=0)
```

## Tables, Figures, Formulas, Blocks, Footnotes

```python
add_table(doc, headers: Sequence[Sequence], rows: Sequence[Sequence], col_widths_mm: Sequence[float], *,
          caption_num=None, caption_title=None, continuation_label=None, unit_right=None,
          header_merges=None, col_aligns=None, no_bottom_border=False, no_inner_h=False,
          double_split_after_col=None, footer_notes=None, header_rows_count=None, add_trailing_spacer=True)
# header_rows_count: None (default) -> ALL header rows repeat on each page; int N -> only the first N rows repeat
# (caption label/dash/spacing, formats and styles come from cfg.elements.table)

add_figure(doc, img_path, caption, *, number=None, width_mm=None, legend_runs=None, note_text=None)

add_formula(doc, omath_inner_xml, number_str=None, punct="", *, explication=None, style=None, font_pt=None)
# OMML builders: omml_run(text, style_italic=True, sz=None, font_name=None)  # sz/font default to elements.formula (28 half-points, Cambria Math)
#   omml_frac, omml_sup, omml_sub, omml_sub_sup, omml_rad, omml_delim, omml_nary, omml_eqarr
add_explication(doc, items: Sequence[tuple[TextContent, str]], *, font_pt=None)

add_toc(doc, levels=None, *, heading=UNSET, placeholder=None)
# defaults from cfg.elements.toc: levels "1-4", heading "СОДЕРЖАНИЕ" (heading=None -> no heading), placeholder text
add_note(doc, content_or_list)
add_example(doc, content_or_list)
add_code_block(doc, lines, caption=None)
add_appendix_heading(doc, code, status: AppendixStatus | str, title)
add_callout_box(doc, title, builder_fn, *, width_mm=None)
doc.add_footnote(paragraph, text_str, *, mark=None) -> int
```

## NIR Structural Elements (`nir_elements.py`)

```python
add_nir_title_page(doc, data: NirTitlePageData)
# NirTitlePageData(ministry=(), org_full_name="", org_short_name="", udk="", nioktr_reg="",
#                  ikrbs_reg="", agreed_by=ApprovalBlock(...), approved_by=ApprovalBlock(...),
#                  nir_title="", report_title="", report_kind="заключительный", stage_number=None,
#                  program_cipher="", book_number=None, book_subtitle="",
#                  supervisors=[SupervisorEntry(...)], place="Москва", year=2026)
# Texts and layout come from cfg.elements.nir.*; `heading=None` below means "use the configured heading".

add_executors_list(doc, groups: Sequence[ExecutorGroup | ExecutorEntry], *, heading=None, in_toc=False)    # "СПИСОК ИСПОЛНИТЕЛЕЙ"
add_nir_abstract(doc, data: NirAbstractData, *, heading=None, in_toc=False)                                # "РЕФЕРАТ"
add_nir_terms(doc, items, *, heading=None, intro=UNSET, as_table=False, sort_alphabetically=True, in_toc=True, strip_trailing_punct=True)   # "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ"
add_nir_abbreviations(doc, items, *, heading=None, intro=UNSET, sort_alphabetically=True, in_toc=True, strip_trailing_punct=True)           # "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ"
add_nir_combined_terms_and_abbreviations(doc, terms, abbreviations, *, heading=None, intro=UNSET, sort_alphabetically=True, in_toc=True)
# intro: UNSET -> configured intro sentence, None -> no intro paragraph, str -> custom text
validate_appendix_code(code, *, allow_latin=True, allow_digits=True) -> str
gost_appendix_code(index, *, latin=False) -> str
```

## Markup (GWML)

Declarative multiline markup over the authoring API. Accepts plain `str` literals (`"""..."""`) in Python and supports standalone `.gw` files with optional `+++ … +++` TOML v2 frontmatter.

- **Conventions in `.py` scripts:**
  1. Call structural / dataclass / callback functions directly in Python (`add_nir_title_page`, `add_executors_list`, `add_nir_abstract`, `doc.add_toc`, `add_nir_terms`, `add_nir_abbreviations`, custom helpers) instead of wrapping them in `<title-page data=@tp/>`, `<executors/>`, `<abstract/>`, `<terms/>`, `<abbreviations/>`, `<toc/>`, or `<call fn=@fn/>` (those tags are primarily for standalone `.gw` files).
  2. Pass **plain `"""..."""` strings only** to `doc.write(...)` — **never** `f"""..."""`, `t"""..."""` (t-strings), or `.format()`. Pass `@name` kwargs only for inline numbered `<formula id=... omml=@expr/>` or `<figure id=... src=@chart>` when `<ref .../>` auto-numbering is needed.

### Entry Points, Config, and CLI

```python
doc.write(markup: str, /, *, base_dir=None, **objects) -> None
render(src: str | Path, out: str | Path, *, config=None, **objects) -> Path   # also from gostwriter
gostwriter.markup.parse(markup: str, *, source="<markup>", base_dir=None) -> list[Node]
gostwriter.markup.check(src: str | Path, *, config=None) -> tuple[DocConfig, list[Node], MarkupState]
MarkupError(message, *, line=None, col=None, source="<markup>")              # also from gostwriter
```

- `cfg.elements.markup` (`MarkupSpec`): `numbering = "continuous" | "by_section"`, `number_sep = "."`, `typographic_dash = True`.
- Numbering state (`doc._markup_state`) persists across consecutive `doc.write()` calls; if mixing `doc.write()` with manual `doc.add_table(caption_num=...)`, pass explicit `n=` in markup.
- CLI (`gostwriter`):
  - `gostwriter build report.gw [-o report.docx] [--pdf]`
  - `gostwriter check report.gw` (parses, checks numbering/refs, table widths, heading levels without saving)

### Block Tags

| Markup | Maps to | Key Attributes |
| --- | --- | --- |
| `# Title` .. `######### Title` | `add_heading` | `{unnumbered}`, `{no-toc}` (implies `numbered=False`) |
| `<p>…</p>` | `add_text` | `style=`, `align=left\|center\|right\|justify` |
| `<point>…</point>` | `add_point` | level-3 (`X.Y.Z`) auto-numbered body point (use under `##`, omit manual number) |
| `- item`, `а) item`, `1) item` | `add_list` | 2+ space indent for nested levels (mixed kinds allowed) |
| `<sources>…</sources>` | `add_bibliography` | `- …` lines |
| `<table>…</table>` | `add_table` (+ body merges) | `id`, `n` (`none`), `title`, `widths` (req., one `*`), `align` (`l c r j`), `continuation`, `unit`, `no-bottom-border`, `no-inner-h`, `split-after`, `repeat`, `spacer`, `rows=@obj`, child `<notes>` |
| `<figure>…</figure>` | `add_figure` | `id`, `n` (`none`), `src` (path or `@obj` Path/Figure/callable), `width`, children `<legend>`, `<note>` |
| `<formula/>` + `<where>` | `add_formula` (+ `add_explication`) | `id`, `n` (`none`), `omml=@expr` (req.), `punct` |
| `<note>…</note>`, `<example>…</example>` | `add_note`, `add_example` | single paragraph or `- …` list |
| `<code>…</code>` | `add_code_block` | `caption` (verbatim body, preserves tabs/blank lines) |
| `<appendix>…</appendix>` | `add_appendix_heading` | `id`, `code`, `status` (req.: `обязательное`/`рекомендуемое`/`справочное`) |
| `<toc/>` | `add_toc` | `levels=1-3`, `heading` (`none` = no heading), `placeholder` |
| `<pagebreak/>` | `raw_doc.add_page_break` | — |
| `<callout>…</callout>` | `add_callout_box` | `title` (req.), `width`; body: paragraphs with inline markup |
| `<call fn=@fn/>` | `fn(doc)` | `fn=@callable` (req.) |
| `<include path/>` / `<include src="…"/>` | recursive file splice | relative to including file; frontmatter in included file is forbidden |
| `<title-page data=@tp/>` | `add_nir_title_page` | `data=@NirTitlePageData` (req.) |
| `<executors/>`, `<abstract/>`, `<terms/>`, `<abbreviations/>` | `add_executors_list` / `add_nir_*` | `data=@obj` (req.), `heading`, `in-toc` |

### Inline Syntax

| Markup | Result | Contexts |
| --- | --- | --- |
| `**bold**`, `*italic*` | `Span(bold=True)` / `Span(italic=True)` | `full`, `rich` |
| `` `code` ``, `<term>…</term>`, `<sp>…</sp>` | `inline_code`, `term_bold`, `letter_spaced` | `full`, `rich` |
| `<sup>…</sup>`, `<sub>…</sub>` | `Span(sup=True)` / `Span(sub=True)` | `full`, `rich` |
| `<span style=… size=… font=… bold italic underline caps>` | `Span(...)` | `full`, `rich` |
| `<fn>…</fn>` | `doc.add_footnote` at mark position (flat text + `<ref/>` + `--`) | `full` only (paragraphs, `<p>`, `<point>`) |
| `<ref id/>` | resolved number (`1`, `2.3`, `А`, `А.1`), forward or backward | `full`, `rich`, `plain` |
| ` -- `, `1--5` | `cfg.dash_char`, `cfg.range_dash_char` (when `typographic_dash=True`) | `full`, `rich`, `plain` |
| `\\ \* \` \< \> \| \^ \- \@ \{ \}` | literal escape | `full`, `rich`, `plain` |

