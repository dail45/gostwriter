---
name: gostwriter-template-dotx
description: Generate empty pre-configured Word templates (.dotx), fill .dotx templates into .docx reports, or customize the document configuration (DocConfig / TOML v2 file - dash style em/en, margins, amendment_right_10mm, fonts, styles) using GostWriter (gostwriter). Defaults to GOST 7.32-2017 unless VKR is explicitly requested.
---

# Creating `.dotx` Templates & Tuning the Configuration

Use `build_dotx_template` to produce clean empty `.dotx` Word templates containing only configured A4 geometry, running headers/footers with `PAGE` fields, all 36 quick styles, multilevel numbering definitions, and hyphenation/field-update settings. Everything in the template comes from a `DocConfig`.

## Default Standard

Always default to **GOST 7.32-2017** (`StandardPreset.GOST_732_2017`) unless the user explicitly asks for a **VKR / Dik 2018** template (`StandardPreset.VKR_DIK_2018`). `build_dotx_template(out)` with no config is GOST 7.32-2017. A `config.toml` in the working directory is never read implicitly: pass it explicitly.

## 1. Build Empty `.dotx` Templates

`build_dotx_template(out_path, config=None)`: `config` is a `DocConfig`, a preset name / `StandardPreset`, or a path to a TOML v2 file.

```python
from pathlib import Path
from gostwriter import Basics, StandardPreset, build_dotx_template, presets, verify_dotx_with_word

# GOST 7.32-2017 template (margins 20/20/30/15 mm, bottom-center PAGE, no doc code, em-dash)
gost_tpl = build_dotx_template("Шаблон_ГОСТ.dotx", StandardPreset.GOST_732_2017)

# With Amendment 1 right margin (10 mm) and en-dash U+2013: these are builder arguments of the preset
cfg = presets.gost_732_2017(Basics(dash="en"), amendment_right_10mm=True)
gost_am_tpl = build_dotx_template("Шаблон_ГОСТ_поправка.dotx", cfg)

# Verify via MS Word COM (Windows only)
# pages, quick_count, margins_mm = verify_dotx_with_word(gost_tpl)
```

Only use the VKR preset when requested for VKR (the document code is part of the config):
```python
vkr = presets.vkr_dik_2018()
vkr.header_footer.doc_code.text = "12345.ДП26"
vkr_tpl = build_dotx_template("Шаблон_ВКР.dotx", vkr)
```

## 2. Fill an Existing `.dotx` into a `.docx` Deliverable

`open_document` natively reads `.dotx` packages, retains every style and numbering ID, and `doc.save("out.docx")` automatically converts the OPC content-type back to `.docx` (`wordprocessingml.document.main+xml`).

```python
from gostwriter import open_document, StandardPreset

doc = open_document("Шаблон_ГОСТ.dotx", StandardPreset.GOST_732_2017)   # second argument = config (None -> GOST)
doc.add_toc()
doc.write(
    """
    # ВВЕДЕНИЕ {unnumbered}

    Текст отчета, созданного поверх корпоративного шаблона DOTX.
    """
)
doc.save("report_from_template.docx")
```

Call `doc.add_toc()` and any NIR front-matter functions (`add_nir_*`) directly in Python, and pass plain `"""..."""` strings only (no `f`-strings, `t`-strings, or `.format()`) to `doc.write(...)`.

## 3. Customize via a TOML v2 Config File or `DocConfig`

The old `config.toml` format (`[general]`, `[typography]`, `[presets.*]`, `default_preset`) and the `toml_path=` / `**overrides` kwargs are gone. The config file is **TOML v2**: `extends = "<preset>"` plus only your differences, strictly validated (unknown key -> `ConfigError` with the dotted path; nothing is silently ignored).

```toml
extends = "gost_732_2017"        # required: "gost_732_2017" or "vkr"

[options]
amendment_right_10mm = true      # IUS No. 12-2018: right margin 10 mm instead of 15 mm

[basics]                         # base values; rebuild styles, numbering and elements as a whole
font_body = "Times New Roman"
size_body_pt = 14
dash = "–"                       # "em" (U+2014, default) or "en" (U+2013): list markers, table/figure captions,
                                 # notes, examples, formula explications, NIR terms/abbreviations
range_dash = "–"                 # dash for numeric ranges without units (1–14)

[page.margins]                   # mm
left_mm = 30

[word]
update_fields_on_open = true     # Word refreshes TOC and PAGE fields on open
auto_hyphenation = true

[styles.heading_1.run]           # edit ANY style by key (paragraph, character or table style)
size_pt = 16

[elements.toc]                   # label texts and element behaviour: any cfg.elements field
heading = "ОГЛАВЛЕНИЕ"
```

Rules: tables merge into the preset, lists and scalars replace; `"@none"` means `None` (TOML has no null); `"@delete"` as a dict-entry value (`styles.<key> = "@delete"`) removes a preset style/numbering; a new `[styles.<key>]` needs `name` and `style_id` (`type = "character"` / `"table"` for non-paragraph styles). The annotated sample is `config.toml` in the repository root.

```python
from gostwriter import build_dotx_template, create_document, load_config

tpl = build_dotx_template("template.dotx", "config.toml")     # a .toml path is accepted as `config`
doc = create_document("config.toml")
cfg = load_config("config.toml")                              # DocConfig: edit in code, pass on as `config`
cfg.styles.update("heading_1", run={"size_pt": 15})
build_dotx_template("template2.dotx", cfg)
```

Equivalent code-level knobs (the TOML tables map 1:1 onto `DocConfig`):

- `Basics.dash`: `"em"` / `"en"` (or `DashStyle.EM_DASH` `"—"` / `DashStyle.EN_DASH` `"–"`); `Basics.range_dash`: `DashStyle.EN_DASH` for numeric intervals.
- `presets.gost_732_2017(..., amendment_right_10mm=True)` / `[options] amendment_right_10mm = true`: `page.margins.right_mm = 10.0` instead of `15.0`.
- `cfg.word.update_fields_on_open = True`: instructs Microsoft Word to refresh `TOC` and `PAGE` fields when opening.
- `cfg.with_basics(dash="en")`: change base values of an already tuned config without losing your edits.

Shell helpers: `python -m gostwriter.config validate my.toml` (strict check, exit code 1 on error) and `python -m gostwriter.config dump gost_732_2017 -o resolved.toml` (full dump of every key and value; add `--diff` to a file/config dump to see only differences from the preset). The ready-made generators accept the same file: `python -m generators.templates.build_gost732_dotx --config my.toml`.

## Runnable Example

See [examples/create_and_fill_template.py](examples/create_and_fill_template.py).
