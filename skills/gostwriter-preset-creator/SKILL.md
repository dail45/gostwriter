---
name: gostwriter-preset-creator
description: Create, validate, and globally install custom Python presets for GostWriter (gostwriter) from university/corporate guidelines or sample .docx/.dotx files. Use whenever a user asks to write a new reusable preset, encode organization/university Word formatting rules, or add/manage presets in ~/.gostwriter/presets.
---

# Creating & Installing Custom Global Presets in GostWriter

Write custom presets as standalone Python modules with a structured `PRESET` metadata header and a `build(basics=None, **options) -> DocConfig` function, then validate and install them globally into `~/.gostwriter/presets/` (`GOSTWRITER_PRESETS_DIR` if set).

Once installed, any script, `.gw` file, TOML v2 config, or AI assistant can use the preset simply by its string name (e.g. `create_document("my_uni")`) without touching `StandardPreset`.

## 1. Required File Contract (`PRESET` Header + `build`)

Every custom preset `.py` file MUST have:
1. A module-level `PRESET` dictionary (or `PresetInfo`) at the top of the file.
2. A callable `build(basics: Basics | None = None, **options) -> DocConfig`.

```python
"""Пресет оформления отчётов и ВКР для <Организация / ВУЗ>."""

from __future__ import annotations

from gostwriter import Basics, DocConfig, presets

PRESET = {
    "name": "bmstu_vkr",                 # canonical string ID: lowercase [a-z0-9_], must not shadow built-ins
    "title": "ВКР МГТУ им. Н.Э. Баумана",
    "description": (
        "Оформление выпускных работ по СТО МГТУ: поля 25/20/30/10 мм, "
        "заголовки разделов по центру прописными, рамка кода, сноски со скобкой."
    ),
    "when_to_use": (
        "Выбирать, когда пользователь упоминает МГТУ, Бауманку, СТО МГТУ "
        "или просит оформить документ по стандарту этого университета."
    ),
    "aliases": ["bmstu", "baumanka"],    # optional extra string names
    "base": "gost_732_2017",             # base preset ("gost_732_2017" | "vkr" | another custom preset)
    "options": {                         # optional builder kwargs documented for humans & AI
        "with_doc_code": "bool — добавить шифр документа в верхний колонтитул",
    },
    # Optional agent behavior rules & semi-templates (automatically read by AI on selection):
    "inherit_instructions": False,       # True = prepend base preset's `instructions` before these
    "instructions": [                    # str or list[str]: what to add/omit, how to use custom styles
        "Не добавляй приложения (<appendix>), если пользователь не просил явно.",
        "Для эпиграфов и выводов по разделу используй кастомный стиль <p style=summary>.",
        "Если выбрана генерация с титульным листом — адаптируй шаблон `title_page` под реквизиты из запроса.",
    ],
    "templates": {                       # optional named code/markup semi-examples (e.g. "title_page")
        "title_page": '''
            doc.add_text("МИНИСТЕРСТВО ...\\n{{ORG_NAME}}", style="no_indent", align="center", first_line_cm=0.0, suppress_hyphens=True)
            doc.add_text("{{TOPIC}}", style="no_indent", align="center", first_line_cm=0.0, space_before_pt=24, suppress_hyphens=True)
            doc.add_text("{{PLACE}} {{YEAR}}", style="no_indent", align="center", first_line_cm=0.0, space_before_pt=36, suppress_hyphens=True)
            doc.raw_doc.add_page_break()
        ''',
    },
}


def build(basics: Basics | None = None, *, with_doc_code: bool = False) -> DocConfig:
    """Собрать DocConfig для пресета 'bmstu_vkr'."""
    cfg = presets.gost_732_2017(basics)
    b = cfg.basics

    cfg.page.margins.top_mm = 25.0
    cfg.page.margins.right_mm = 10.0

    cfg.styles.update(
        "heading_1",
        run={"all_caps": True, "size_pt": b.size_body_pt},
        para={"align": "center", "first_line_cm": 0.0},
    )
    cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"

    if with_doc_code:
        from gostwriter import DocCodeSpec

        cfg.header_footer.page_number.where = "top"
        cfg.header_footer.doc_code = DocCodeSpec(
            text="00000000.ДП26", font=b.font_body, size_pt=b.size_body_pt
        )

    cfg.validate()
    return cfg
```

### Critical Rules for `PRESET` & `build()`

1. **Always forward `basics` to the base builder** (`presets.gost_732_2017(basics)`, `presets.vkr_dik_2018(basics)`, or `get_preset("<base>", basics)`). If you omit `basics`, `DocConfig.with_basics(...)` and TOML `[basics]` overrides break.
2. **Use `b = cfg.basics` instead of hardcoding body font/sizes**, unless the target standard explicitly forbids changing them.
3. **Never reuse built-in names or aliases** (`gost_732_2017`, `gost`, `gost_732`, `7.32_2017`, `nir`, `vkr`, `vkr_dik`, `vkr_dik_2018`, `dik`). They are protected by the registry.
4. **Write crisp `description` and `when_to_use` fields**: `gostwriter-preset-selector` relies on these exact fields to choose between built-in and custom presets automatically.
5. **Use `instructions` and `templates` to extend AI behavior**:
   - `instructions`: list structural/content rules that cannot be expressed in OOXML styles alone (e.g. *do not generate appendices*, *always add section conclusions*, *use custom `<p style=...>` for quotes*, *ask for student group and supervisor before building*).
   - `templates["title_page"]`: provide a clean `gostwriter` semi-example with `{{PLACEHOLDER}}` slots whenever a university/org uses a non-GOST title page (use `style="no_indent"`, `first_line_cm=0.0`, `suppress_hyphens=True`, borderless signature tables via `set_table_borders(..., nil)` / `set_table_cell_margins(...)`, and `doc.raw_doc.add_page_break()` at the end). The agent will adapt that template with the user's real title, author, group, and supervisor.
6. **Derived styles (`builtin_heading_1..9`, `headings` numbering level 0)**: `get_preset()` automatically runs `finalize(cfg)` after `build()`, and `cfg.validate()` checks all style/numbering/element references. Call `cfg.validate()` inside `build()` during development or let `preset validate` check it.
7. **Full `DocConfig` API reference**: see [api_reference.md](../gostwriter-authoring/references/api_reference.md) for all `page`, `header_footer`, `word`, `styles`, `numbering`, and `elements` knobs. Helpers from `gostwriter.config.presets._common` (`set_h1`, `set_toc_indents`, `set_code_frame`, `set_explication_tabs`, `set_explication_dik`, `set_appendix_caps`, `finalize`) are also available if needed, though `cfg.styles.update(...)` and `cfg.elements.*` cover most overrides cleanly.

### Extending Another Custom Preset

Any custom preset can inherit formatting and/or `instructions` from another custom preset (not only from `"gost_732_2017"` or `"vkr"`):

```python
from gostwriter import Basics, DocConfig, get_preset

PRESET = {
    "name": "bmstu_lab",
    "title": "Лабораторная работа МГТУ",
    "description": "Наследует оформление bmstu_vkr, но с правым полем 15 мм и без оглавления/приложений.",
    "when_to_use": "Когда пользователь просит лабораторную работу по правилам МГТУ.",
    "base": "bmstu_vkr",
    "inherit_instructions": True,   # False (default) = override instructions completely; True = prepend parent's
    "instructions": [
        "Не добавляй оглавление (add_toc) и титульник НИР — используй шаблон титульника лабораторной.",
    ],
}

def build(basics: Basics | None = None) -> DocConfig:
    cfg = get_preset("bmstu_vkr", basics)
    cfg.page.margins.right_mm = 15.0
    return cfg
```

## 2. Authoring Workflows

### A. Start from a Template (`preset init`)
```bash
gostwriter-config preset init my_uni.py --name my_uni --base gost_732_2017
```
Edit `PRESET` metadata and `build()` to apply only the differences from the base preset.

### B. From University / Organization Guidelines (Text / PDF)
1. Identify the closest base preset (`"gost_732_2017"` vs `"vkr"`).
2. Map each requirement to `DocConfig`:
   - Margins / page size -> `cfg.page.margins` (`top_mm`, `bottom_mm`, `left_mm`, `right_mm`, `gutter_mm`)
   - Page numbers & header code -> `cfg.header_footer.page_number` (`where = "top" | "bottom"`, `align`), `cfg.header_footer.doc_code`
   - Default typography / dashes / list indents -> `Basics(...)` defaults or style updates
   - Headings (`heading_1..9`, `heading_unnumbered`, `heading_no_toc`, `point`) -> `cfg.styles.update(...)`
   - Tables / figures / formulas / notes / examples / code blocks / appendices / TOC / footnotes -> `cfg.styles.update(...)` + `cfg.elements.*`
   - Extra custom styles -> `cfg.styles.add(...)` or `cfg.styles.derive(...)`
   - Document conversion recognition (`convert_to_preset`) -> `cfg.elements.conversion`

### C. Reverse-Engineering from a Sample `.docx` / `.dotx`
When the user provides an example Word document instead of written rules, inspect its actual geometry and styles before writing `build()`:

```python
from gostwriter import open_raw_package

doc = open_raw_package("sample.docx")
for i, sec in enumerate(doc.sections):
    mm = lambda v: round(v.mm, 1) if v is not None else None
    print(f"Section {i}: {mm(sec.page_width)}x{mm(sec.page_height)} mm, "
          f"margins T={mm(sec.top_margin)} B={mm(sec.bottom_margin)} "
          f"L={mm(sec.left_margin)} R={mm(sec.right_margin)}, "
          f"diff_first={sec.different_first_page_header_footer}")

for st in doc.styles:
    if st.name in {"Normal", "Heading 1", "Heading 2", "Heading 3", "Заголовок 1 (Раздел)"} or any(p.style == st for p in doc.paragraphs):
        pf = getattr(st, "paragraph_format", None)
        font = getattr(st, "font", None)
        print(st.name, "| font:", getattr(font, "name", None), getattr(font, "size", None),
              "bold=", getattr(font, "bold", None), "caps=", getattr(font, "all_caps", None),
              "| align=", getattr(pf, "alignment", None),
              "first=", getattr(pf, "first_line_indent", None),
              "line=", getattr(pf, "line_spacing", None))
```
Also inspect `sec.header.paragraphs` / `sec.footer.paragraphs` for page number placement and running header text, `doc.tables` for cell borders, header bolding, and margins, and `doc.paragraphs` before the first heading/page break to capture the sample's title-page structure into `PRESET["templates"]["title_page"]`.

## 3. Validate, Install Globally & Verify

1. **Validate before installing** (runs metadata check, conflict check, `build(None)`, `build(Basics(...))`, and `cfg.validate()`):
   ```bash
   gostwriter-config preset validate my_uni.py
   ```
2. **Install globally** into `~/.gostwriter/presets/` (or `GOSTWRITER_PRESETS_DIR`):
   ```bash
   gostwriter-config preset add my_uni.py
   # Use --force when updating an already installed user preset:
   gostwriter-config preset add my_uni.py --force
   ```
3. **Verify discovery & build a smoke `.docx`**:
   ```bash
   gostwriter-config presets --json
   gostwriter-config preset show my_uni
   gostwriter-config dump my_uni --diff
   ```
   ```python
   from gostwriter import create_document

   doc = create_document("my_uni")
   doc.write("# ВВЕДЕНИЕ {unnumbered}\n\nПроверка пользовательского пресета.")
   doc.save("smoke_my_uni.docx")
   ```
4. **Manage / remove** user presets:
   ```bash
   gostwriter-config preset remove my_uni
   ```

## Runnable Example

See [examples/sample_uni_preset.py](examples/sample_uni_preset.py) for a complete, valid custom preset module ready for `gostwriter-config preset validate` and `gostwriter-config preset add`.
