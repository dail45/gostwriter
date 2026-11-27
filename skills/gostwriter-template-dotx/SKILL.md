---
name: gostwriter-template-dotx
description: Generate empty pre-configured Word templates (.dotx), fill .dotx templates into .docx reports, or customize the document configuration (DocConfig / TOML v2 / global presets) using GostWriter (gostwriter). Supports built-in GOST 7.32-2017 (default), VKR Dik 2018, and user presets in ~/.gostwriter/presets.
---

# Creating `.dotx` Templates & Tuning the Configuration

Use `build_dotx_template` to produce clean empty `.dotx` Word templates containing only configured A4 geometry, running headers/footers with `PAGE` fields, all 36 quick styles, multilevel numbering definitions, and hyphenation/field-update settings. Everything in the template comes from a `DocConfig`.

## Preset Discovery & Default Standard

Check installed presets first with `gostwriter-config presets --json` or `list_presets()` (see `gostwriter-preset-selector`), and pass the chosen preset name as a string (`"gost_732_2017"`, `"vkr"`, or any custom preset installed in `~/.gostwriter/presets/`). If the selected preset defines `instructions` or `templates` (e.g. `templates["title_page"]` when filling a `.dotx` into `.docx`), follow them strictly (explicit user request > preset `instructions` > general defaults). Default to **`"gost_732_2017"`** when no specific standard or custom preset matches the request. `build_dotx_template(out)` with no config uses `"gost_732_2017"`. A `config.toml` in the working directory is never read implicitly: pass it explicitly.

## 1. Build Empty `.dotx` Templates

`build_dotx_template(out_path, config=None)`: `config` is a `DocConfig`, a preset name string (or `StandardPreset` for compatibility), or a path to a TOML v2 file.

```python
from pathlib import Path
from gostwriter import Basics, build_dotx_template, get_preset, presets, verify_dotx_with_word

# GOST 7.32-2017 template (margins 20/20/30/15 mm, bottom-center PAGE, no doc code, em-dash)
gost_tpl = build_dotx_template("Шаблон_ГОСТ.dotx", "gost_732_2017")

# Or any global user preset by its string name:
# custom_tpl = build_dotx_template("Шаблон_ВУЗ.dotx", "my_uni")

# With Amendment 1 right margin (10 mm) and en-dash U+2013: these are builder arguments of the preset
cfg = presets.gost_732_2017(Basics(dash="en"), amendment_right_10mm=True)
gost_am_tpl = build_dotx_template("Шаблон_ГОСТ_поправка.dotx", cfg)

# Verify via MS Word COM (Windows only)
# pages, quick_count, margins_mm = verify_dotx_with_word(gost_tpl)
```

Only use `"vkr"` when requested for VKR Dik 2018 (the document code is part of the config):
```python
vkr = get_preset("vkr")
vkr.header_footer.doc_code.text = "12345.ДП26"
vkr_tpl = build_dotx_template("Шаблон_ВКР.dotx", vkr)
```

## 2. Fill an Existing `.dotx` into a `.docx` Deliverable

`open_document` natively reads `.dotx` packages, retains every style and numbering ID, and `doc.save("out.docx")` automatically converts the OPC content-type back to `.docx` (`wordprocessingml.document.main+xml`).

```python
from gostwriter import open_document

doc = open_document("Шаблон_ГОСТ.dotx", "gost_732_2017")   # second argument = config (None -> "gost_732_2017")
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

Shell helpers: `gostwriter-config validate my.toml`, `gostwriter-config dump gost_732_2017 -o resolved.toml` (`--diff` for differences only), and global preset management `gostwriter-config presets --json`, `gostwriter-config preset init|validate|add|show|remove` (also `python -m gostwriter.config ...`). Ready-made generators accept the same config: `python -m generators.templates.build_gost732_dotx --config my.toml`.

To author and install a reusable custom preset globally in `~/.gostwriter/presets/`, see `gostwriter-preset-creator`.

## Runnable Example

See [examples/create_and_fill_template.py](examples/create_and_fill_template.py).
