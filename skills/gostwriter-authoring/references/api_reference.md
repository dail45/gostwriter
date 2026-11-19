# GostWriter (`gostwriter`) Authoring API Reference

All symbols below are importable directly from `gostwriter`.

## Document Lifecycle

```python
create_document(preset=None, *, config=None, toml_path=None, **overrides) -> GostDocument
open_document(path, *, preset=None, config=None, toml_path=None, apply_preset=False,
              convert_builtin_styles=True, clear_direct_formatting=True,
              restyle_tables=False, update_headers=True, **overrides) -> GostDocument
build_dotx_template(out_path, *, preset=None, config=None, toml_path=None, **overrides) -> Path
save_docx(doc, path) -> Path   # also doc.save("out.docx")
save_dotx(doc, path) -> Path   # also doc.save("out.dotx")
update_and_export_pdf(docx_path, pdf_path=None) -> tuple[int, int, int]
verify_dotx_with_word(dotx_path) -> tuple[int, int, tuple[float, float, float, float]]
```

## Enums

- `StandardPreset`: `GOST_732_2017` (`"gost_732_2017"`), `VKR_DIK_2018` (`"vkr"`)
- `DashStyle`: `EM_DASH` (`"—"`, default), `EN_DASH` (`"–"`)
- `PageNumberPosition`: `BOTTOM_CENTER`, `TOP_CENTER`, `TOP_WITH_CODE`
- `ListKind`: `DASH`, `LETTER`, `DIGIT`, `BIBLIOGRAPHY`
- `NestedListIndentMode`: `ZERO` (`"zero"`, default), `STAIRCASE` (`"staircase"`)
- `AppendixStatus`: `MANDATORY` (`"обязательное"`), `RECOMMENDED` (`"рекомендуемое"`), `INFORMATIVE` (`"справочное"`)
- `CharacterStyle`: `INLINE_CODE`, `LETTER_SPACED`, `TERM_BOLD`
- `ParagraphStyle` (33 styles):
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

add_text(doc, content="", style=ParagraphStyle.NORMAL, *, align=None,
         space_before_pt=None, space_after_pt=None, first_line_cm=None,
         left_indent_cm=None, right_indent_cm=None, line_spacing=None,
         keep_with_next=None, suppress_hyphens=None, num_id=None, ilvl=0)

add_heading(doc, title, level=1, *, numbered=True, in_toc=True)
add_point(doc, content)  # ParagraphStyle.POINT
```

## Lists

```python
add_list(doc, items, kind=ListKind.DASH, *, level=0, auto_punctuate=False,
         punct_separator=";", punct_end=".", strict_gost_letters=True)
add_dash_list(doc, items, *, level=0, **kwargs)
add_letter_list(doc, items, *, level=0, **kwargs)
add_digit_list(doc, items, *, level=0, **kwargs)         # level=0 (1.25 cm), level=1 (1.75 cm)
add_bibliography(doc, items, *, level=0)
```

## Tables, Figures, Formulas, Blocks, Footnotes

```python
add_table(doc, headers: Sequence[Sequence], rows: Sequence[Sequence], col_widths_mm: Sequence[float], *,
          caption_num=None, caption_title=None, continuation_label=None, unit_right=None,
          header_merges=None, col_aligns=None, no_bottom_border=False, no_inner_h=False,
          double_split_after_col=None, footer_notes=None, header_rows_count=1, add_trailing_spacer=True)

add_figure(doc, img_path, caption, *, number=None, width_mm=None, legend_runs=None, note_text=None)

add_formula(doc, omath_inner_xml, number_str=None, punct="", *, explication=None, style=ParagraphStyle.FORMULA)
# OMML builders: omml_run(text, style_italic=True, sz=28), omml_frac, omml_sup, omml_sub,
# omml_sub_sup, omml_rad, omml_delim, omml_nary, omml_eqarr
add_explication(doc, items: Sequence[tuple[TextContent, str]])

add_toc(doc, levels="1-4", *, heading="СОДЕРЖАНИЕ", placeholder=...)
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

add_executors_list(doc, groups: Sequence[ExecutorGroup | ExecutorEntry], *, heading="СПИСОК ИСПОЛНИТЕЛЕЙ", in_toc=False)
add_nir_abstract(doc, data: NirAbstractData, *, heading="РЕФЕРАТ", in_toc=False)
add_nir_terms(doc, items, *, heading="ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ", as_table=False, sort_alphabetically=True, in_toc=True)
add_nir_abbreviations(doc, items, *, heading="ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ", sort_alphabetically=True, in_toc=True)
add_nir_combined_terms_and_abbreviations(doc, terms, abbreviations, *, sort_alphabetically=True, in_toc=True)
validate_appendix_code(code, *, allow_latin=True, allow_digits=True) -> str
gost_appendix_code(index, *, latin=False) -> str
```
