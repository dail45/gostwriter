---
name: gostwriter-preset-selector
description: Discover all installed GostWriter presets (built-in and global user presets in ~/.gostwriter/presets) and select the right preset name as a plain string for any document authoring, editing, conversion, or .dotx template request. Always use before choosing a preset when working with GostWriter.
---

# Discovering & Selecting GostWriter Presets

Never assume that only GOST 7.32-2017 and VKR Dik 2018 exist. Users can install custom global presets in `~/.gostwriter/presets/` (`GOSTWRITER_PRESETS_DIR`), and every preset is passed to GostWriter simply by its **string name** (no `StandardPreset` enum required).

## Step 1: Discover All Available Presets

Always query the live registry before choosing a preset:

```bash
gostwriter-config presets --json
```

Or in Python:

```python
from gostwriter import list_presets

for p in list_presets():
    print(p.to_dict())
```

Each entry exposes:
- `name`: canonical string identifier to pass into GostWriter (e.g. `"gost_732_2017"`, `"vkr"`, `"bmstu_vkr"`).
- `title`: short human-readable title.
- `description`: formatting rules and differences.
- `when_to_use`: explicit matching criteria / trigger scenarios.
- `aliases`: alternative string names that resolve to this preset.
- `options`: supported keyword arguments (e.g. `amendment_right_10mm`).
- `instructions`: list of behavioral rules for the AI agent (e.g. what blocks/sections to include or omit, custom styles to use, what user fields to ask for).
- `templates`: dictionary of named code/markup semi-examples provided by the preset (for example `templates["title_page"]`).
- `source`: `"builtin"`, `"user"`, or `"runtime"`.

You can also inspect one preset in detail with `gostwriter-config preset show <name> --json` (or `get_preset_info("<name>")`). If a user says their custom preset is missing, run `gostwriter-config presets --all --json` (or `list_presets(include_broken=True)`) to inspect the `error` field of broken files.

## Step 2: Match the User's Request to the Right Preset

Evaluate the user's request against `name`, `title`, `description`, `when_to_use`, and `aliases` in priority order:

1. **Explicit preset name or alias**: user named a preset or alias directly (e.g. `"bmstu_vkr"`, `"bmstu"`, `"vkr"`, `"gost_732_2017"`). Use that canonical string `name`.
2. **Specific university / organization / standard match**: user mentioned an organization, department, university, or document standard that matches a `"user"` (or specialized) preset's `title` / `description` / `when_to_use`. Prefer that specific custom preset over generic `"vkr"` or `"gost_732_2017"`.
3. **VKR / Dik 2018 explicitly requested (and no specific custom preset matches)**: user asked for ВКР / дипломное проектирование / методика Д.И. Дика -> use `"vkr"`.
4. **General report or no standard specified**: user asked for a НИР report, technical report, or did not specify a standard -> default to `"gost_732_2017"`.
5. **Ambiguity**: if two or more presets match equally well (e.g. multiple university VKR presets exist and the user only asked for "ВКР без уточнения вуза"), briefly show the matching presets (`name` + `title` + key difference) and ask the user which one to apply.
6. **New standard not yet installed**: if the user asks to follow new guidelines that do not match any available preset:
   - For a reusable preset -> use `gostwriter-preset-creator` to write and globally install a new preset.
   - For one-off tweaks -> load the closest preset with `get_preset("<name>")` or a TOML v2 file (`extends = "<name>"`).

Check `options` on the selected preset as well (for example, if the user requests a 10 mm right margin under GOST 7.32-2017, pass `amendment_right_10mm=True` to `get_preset("gost_732_2017", amendment_right_10mm=True)`).

## Step 3: Pass the Selected Preset as a Plain String

Use the selected string name directly across all GostWriter entry points (do not add or rely on `StandardPreset` enum members):

```python
from gostwriter import (
    Basics,
    build_dotx_template,
    convert_to_preset,
    create_document,
    get_preset,
    open_document,
)

# 1. Direct string preset name:
doc = create_document("bmstu_vkr")
doc = open_document("draft.docx", "bmstu_vkr", apply_preset=True)
convert_to_preset(doc, "bmstu_vkr")
build_dotx_template("template.dotx", "bmstu_vkr")

# 2. With Basics or preset builder options:
cfg = get_preset("gost_732_2017", Basics(dash="en"), amendment_right_10mm=True)
doc = create_document(cfg)
```

In `.gw` frontmatter or TOML v2 config files:
```toml
extends = "bmstu_vkr"
```

Never invent unregistered preset names; if `get_preset()` raises `ConfigError`, verify available names via `gostwriter-config presets --json`.

## Step 4: Read & Apply Preset `instructions` and `templates`

Whenever the selected preset contains non-empty `instructions` or `templates`:
1. **Follow `instructions` strictly** during authoring, editing, or template generation (e.g. omit appendices if instructed, add required summary blocks, use custom styles by their key).
2. **Apply priority order**: explicit request from the user in the current conversation > preset `instructions` > general skill defaults.
3. **Adapt `templates` (e.g. `templates["title_page"]`)**: if a template is provided for a title page or structural block, use it as the layout blueprint and populate its placeholders/fields with the user's real content (asking briefly if critical fields like author/topic/supervisor are missing and cannot be inferred).
