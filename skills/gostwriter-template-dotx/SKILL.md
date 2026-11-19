---
name: gostwriter-template-dotx
description: Generate empty pre-configured Word templates (.dotx), fill .dotx templates into .docx reports, or customize config.toml / StyleConfig typography (dash style em/en, margins, amendment_right_10mm, fonts) using GostWriter (gostwriter). Defaults to GOST 7.32-2017 unless VKR is explicitly requested.
---

# Creating `.dotx` Templates & Tuning Typography Configuration

Use `build_dotx_template` to produce clean empty `.dotx` Word templates containing only configured A4 geometry, running headers/footers with `PAGE` fields, all 34 quick styles, multilevel numbering definitions, and hyphenation/field-update settings.

## Default Standard

Always default to **`StandardPreset.GOST_732_2017`** unless the user explicitly asks for a **VKR / Dik 2018** template (`StandardPreset.VKR_DIK_2018`).

## 1. Build Empty `.dotx` Templates

```python
from pathlib import Path
from gostwriter import DashStyle, StandardPreset, build_dotx_template, verify_dotx_with_word

# GOST 7.32-2017 template (margins 20/20/30/15 mm, bottom-center PAGE, no doc code, em-dash)
gost_tpl = build_dotx_template("Шаблон_ГОСТ.dotx", preset=StandardPreset.GOST_732_2017)

# With Amendment 1 right margin (10 mm) and en-dash U+2013
gost_am_tpl = build_dotx_template(
    "Шаблон_ГОСТ_поправка.dotx",
    preset=StandardPreset.GOST_732_2017,
    amendment_right_10mm=True,
    dash=DashStyle.EN_DASH,
)

# Verify via MS Word COM (Windows only)
# pages, quick_count, margins_mm = verify_dotx_with_word(gost_tpl)
```

Only use `StandardPreset.VKR_DIK_2018` when requested for VKR:
```python
vkr_tpl = build_dotx_template("Шаблон_ВКР.dotx", preset=StandardPreset.VKR_DIK_2018, doc_code="12345.ДП26")
```

## 2. Fill an Existing `.dotx` into a `.docx` Deliverable

`open_document` natively reads `.dotx` packages, retains every style and numbering ID, and `doc.save("out.docx")` automatically converts the OPC content-type back to `.docx` (`wordprocessingml.document.main+xml`).

```python
from gostwriter import open_document, StandardPreset

doc = open_document("Шаблон_ГОСТ.dotx", preset=StandardPreset.GOST_732_2017)
doc.add_toc()
doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False)
doc.add_text("Текст отчета, созданного поверх корпоративного шаблона DOTX.")
doc.save("report_from_template.docx")
```

## 3. Customize via `config.toml` or `StyleConfig`

Pass `toml_path="path/to/config.toml"` or keyword overrides to `create_document`, `open_document`, `build_dotx_template`, or `convert_to_preset`:

- `dash`: `DashStyle.EM_DASH` (`"—"`, `\u2014`, default) or `DashStyle.EN_DASH` (`"–"`, `\u2013`) — or `"em"` / `"en"` in TOML. Affects bullet markers (`LIST_DASH`), table captions, figure captions, notes, examples, formula explications, and NIR terms/abbreviations.
- `range_dash`: `DashStyle.EN_DASH` (`"–"`) for numeric intervals.
- `amendment_right_10mm=True`: sets `margin_right_mm = 10.0` (IUS No. 12-2018 amendment to GOST 7.32-2017) instead of `15.0`.
- `update_fields_on_open=True`: instructs Microsoft Word to refresh `TOC` and `PAGE` fields when opening.

## Runnable Example

See [examples/create_and_fill_template.py](examples/create_and_fill_template.py).
