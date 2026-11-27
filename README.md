# GostWriter (`gost-writer`)

[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![GitHub Repository](https://img.shields.io/badge/GitHub-dail45%2Fgostwriter-181717.svg?logo=github)](https://github.com/dail45/gostwriter)

**GostWriter** — Python-библиотека (`gostwriter`), набор генераторов эталонных документов и коллекция AI-скиллов для программной вёрстки, неразрушающего редактирования и нормоконтроля документов Microsoft Word (`.docx` и `.dotx`) по **ГОСТ 7.32-2017** (отчёты о НИР) и методическому пособию **ВКР Д. И. Дика (2018)**.

> **Идея названия:** *Ghostwriter* (невидимый соавтор) $\rightarrow$ **GostWriter** (твой персональный помощник, который берёт на себя всю боль ГОСТа, стандартов оформления и нормоконтроля).  
> **Репозиторий:** [`https://github.com/dail45/gostwriter`](https://github.com/dail45/gostwriter)  
> **Пакет:** `gost-writer` | **Импорт:** `import gostwriter`

---

## Зачем нужен GostWriter

Оформление отчётов о НИР, пояснительных записок и ВКР вручную или обычным `python-docx` ломается на деталях стандарта: многоуровневая нумерация сбрасывается и перемешивается, Word «разрезает» плейсхолдеры по разным XML-прогонам (`<w:r>`), таблицы рвутся без повтора шапки, подписи растягиваются или выравниваются неверно, а попытка перевести существующий черновик под ГОСТ затирает списки и сноски.

**GostWriter** решает это на уровне чистого OOXML и высокоуровневого Python API:

- **Два нормативных пресета из коробки:** `presets.gost_732_2017(...)` (включая опциональную Поправку ИУС № 12-2018 для правого поля `10 мм`) и `presets.vkr_dik_2018(...)`; в `create_document` / `open_document` / `build_dotx_template` их можно передать и именем: `StandardPreset.GOST_732_2017` / `StandardPreset.VKR_DIK_2018`. По умолчанию везде используется ГОСТ 7.32-2017.
- **Конфигурация, в которой настраивается всё:** единый объект `DocConfig` (базовые величины `Basics`, страница, колонтитулы, настройки Word, **все** стили, схемы нумерации и поведение элементов `elements.*`), точечные правки кодом и конфиг-файл TOML v2 со строгой проверкой ключей (подробнее — в разделе [«Конфигурация»](#конфигурация)).
- **Единая система 36 экспресс-стилей Word:** перечисления `ParagraphStyle` и `CharacterStyle` со стабильными ASCII `styleId`, скрытием лишних встроенных стилей галереи и нативной многоуровневой нумерацией перечислений (обычный уровень `1,25 см`, вложенный `1,75 см`). Каждый стиль — запись в `cfg.styles`, которую можно изменить, удалить или дополнить своим.
- **Соблюдение типографики ГОСТ 7.32-2017:** автоматический пропуск запрещённых букв `ё, з, й, о, ч, ъ, ы, ь` в перечислениях (при >7 пунктах), валидация кодов приложений (`А`–`Я` без запрещённых букв и латиницы `I, O`), централизованная настройка тире (`em dash —` по умолчанию или `en dash –` через `Basics(dash="en")` либо `[basics]` в TOML), расстановка автопереносов.
- **Сложные структурные элементы:** конструктор титульных листов НИР, списка исполнителей и реферата (`nir_elements`), OMML-формулы с табуляцией номера и автоматическим блоком экспликации «где …», таблицы с повтором шапки и объединением ячеек, рисунки, листинги кода и постраничные сноски.
- **Неразрушающее редактирование и конвертация:** безопасное открытие существующих `.docx` и `.dotx` (`open_document`), поиск якорей, вставка в любую точку документа (`insert_before`, `insert_after`, `insert_at_section_end`), замена текста в split-runs, правка строк таблиц и перевод произвольных документов в целевой пресет (`convert_to_preset`) с сохранением альбомных секций, сносок, пользовательских списков и безрамочных макетных таблиц.
- **Чистые `.dotx`-шаблоны и Word COM:** генерация пустых шаблонов Word без мусорных абзацев и автоматическое обновление автооглавления (`TOC`), номеров страниц и экспорт в PDF через MS Word (на Windows).
- **Встроенные AI-скиллы (`skills/`):** готовые инструкции, справочники API и исполняемые примеры для AI-ассистентов (по умолчанию ориентированы на ГОСТ 7.32-2017).

---

## Сравнение поддерживаемых пресетов

| Параметр | `StandardPreset.GOST_732_2017` | `StandardPreset.VKR_DIK_2018` |
| --- | --- | --- |
| Назначение | Отчёты о НИР, технические отчёты по ГОСТ 7.32-2017 | ВКР / пояснительные записки по пособию Д. И. Дика (2018) |
| Поля (верх / низ / лев / прав), мм | `20 / 20 / 30 / 15` (`10` при `amendment_right_10mm=True`) | `25 / 15 / 25 / 10` |
| Ширина полосы набора | `165,0 мм` (`170,0 мм` с поправкой) | `175,0 мм` |
| Нумерация страниц (`header_footer`) | Внизу по центру (`page_number.where = "bottom"`), без шифра (`doc_code = None`) | Вверху, под номером — шифр документа (`page_number.where = "top"`, `doc_code.text`) |
| Заголовки разделов (`styles.heading_1`) | С абзацного отступа `1,25 см`, строчными (`run.all_caps = false`, `para.align = "left"`) | По центру, `ALL CAPS`, отступ `0 см` |
| Разрядка «Т а б л и ц а» / «П р и м е ч а н и е» | Отключена (`elements.table.caption.label_char_style = None`, `elements.note.label_char_style = None`) | Включена `1,5 пт` (`label_char_style = "letter_spaced"`) |
| Шапка таблиц / слово «Пример» | Обычное начертание (`12 пт` / `14 пт`) | Полужирное / полужирный курсив |
| Интервалы вокруг формул / «где …» | `14 пт` до/после; «где» с отступа `1,25 см` (`elements.formula.explication.mode = "tabs"`) | `6 пт` до/после; «где» от края полосы `0 см` (`mode = "dik_dynamic"`) |
| Блоки листингов кода (`styles.code_block.para`) | Без рамки и заливки | Светло-серая заливка `#F7F7F7` (`shading`) и рамка (`borders`) |
| Нумерация сносок | Верхний индекс без скобки (`elements.footnote.closing_paren = False`) | Верхний индекс со скобкой `)` (`closing_paren = True`) |
| Заголовки приложений | Статус прямой полужирный; название строчными (`elements.appendix.title_upper = False`) | Статус курсив; название `ALL CAPS` (`title_upper = True`) |

Подробный разбор всех отличий зафиксирован в аналитическом отчёте [docs/reports/gost_7_32_2017_discrepancies.md](docs/reports/gost_7_32_2017_discrepancies.md).

---

## Установка

Требуется **Python 3.11+**. Базовые зависимости — `python-docx>=1.1.0` и `lxml>=4.9.0`.

```bash
# Установка библиотеки в режиме разработки (editable)
pip install -e .

# С поддержкой построения диаграмм (matplotlib) и тестов
pip install -e ".[charts,dev]"
```

> Для автоматического обновления полей оглавления и экспорта PDF (`--update-toc`, `--verify-word`, `update_and_export_pdf`) на Windows требуется установленный Microsoft Word (COM-автоматизация). Все операции генерации, редактирования и автотесты работают и без Word на любых ОС (Windows, Linux, macOS).

---

## Быстрый старт

### 1. Создание нового документа по ГОСТ 7.32-2017

Приоритетный способ написания отчётов в `.py`-скрипте — **прямые вызовы Python-функций** для структурных блоков (`add_nir_title_page`, `add_executors_list`, `add_nir_abstract`, `doc.add_toc`, `add_nir_terms`, `add_nir_abbreviations`) и **обычные `"""..."""`-строки разметки GWML** (без `f`/`t`-строк и `.format()`) в `doc.write(...)`:

```python
from gostwriter import (
    StandardPreset,
    create_document,
    omml_frac,
    omml_run,
)

# По умолчанию создаётся отчёт строго по ГОСТ 7.32-2017 (create_document() без аргументов делает то же самое).
# Для ВКР по методичке Дика передайте StandardPreset.VKR_DIK_2018; для своих настроек — DocConfig или путь к .toml
# (см. раздел «Конфигурация»).
doc = create_document(StandardPreset.GOST_732_2017)
doc.add_toc()

formula = omml_run("K = ") + omml_frac(omml_run("A"), omml_run("B"))

doc.write(
    """
    # ВВЕДЕНИЕ {unnumbered}

    Вводный абзац автоматически оформляется шрифтом Times New Roman 14 пт с отступом 1,25 см.

    # Аналитическая часть

    Модуль `gostwriter.editor` поддерживает **неразрушающее редактирование**.<fn>В пресете ГОСТ 7.32-2017 сноска оформляется без закрывающей скобки.</fn>

    - первый элемент перечисления
    - второй элемент

    1) пункт с отступом 1,25 см
      1) вложенный пункт с отступом 1,75 см

    Основные параметры приведены в таблице <ref tab:page/> и формуле (<ref eq:k/>).

    <table id=tab:page title="Основные параметры страницы" widths="* 80">
    Метрика              | Значение
    ===
    Полоса набора        | 165,0 мм
    Межстрочный интервал | 1,5
    </table>

    <formula id=eq:k omml=@k_expr/>
    <where>
    A | целевой показатель
    B | базовое значение
    </where>

    <appendix id=app:a status=справочное>Дополнительные материалы</appendix>

    Текст приложения (см. таблицу <ref tab:page/>).
    """,
    k_expr=formula,
)

doc.save("report_gost.docx")
```

> Все элементы также доступны через низкоуровневые Python-методы (`doc.add_heading`, `doc.add_text`, `doc.add_table`, `doc.add_formula`, `doc.add_figure`, `doc.add_appendix_heading` — удобно для циклов и позиционной вставки через `with doc.insert_after(...)`). См. [api_reference.md](skills/gostwriter-authoring/references/api_reference.md).

### 2. Неразрушающее открытие, вставка в любом месте и конвертация пресетов

`open_document` сохраняет существующие списки, сноски, формулы, рисунки, альбомные секции и безрамочные таблицы (даже при включённом `restyle_tables=True`):

```python
from gostwriter import StandardPreset, append_table_row, get_preset, open_document, set_table_cell

# Открываем произвольный черновик .docx (или шаблон .dotx) с переводом в ГОСТ 7.32-2017
# (вторым аргументом — DocConfig, имя пресета/StandardPreset или путь к .toml; без него — ГОСТ 7.32-2017)
doc = open_document(
    "draft.docx",
    StandardPreset.GOST_732_2017,
    apply_preset=True,
    restyle_tables=True,
)

# Заполнение переменных даже при разрыве {{...}} между несколькими <w:r> в Word
doc.fill_placeholders({"AUTHOR": "Иванов И. И.", "YEAR": "2026"})

# Позиционная вставка относительно любого абзаца или в конец раздела
with doc.insert_before("{{LIST_ANCHOR}}", replace_anchor=True):
    doc.add_digit_list(["Проверен импорт", "Сохранены исходные сноски"], auto_punctuate=True)

with doc.insert_at_section_end("Аналитическая часть"):
    doc.add_note("Итоговый комментарий в конце раздела.")

# Редактирование ячеек и строк найденной таблицы
tbl = doc.find_table(header_contains="Метрика")
set_table_cell(tbl, 1, 1, "Обновлено")
append_table_row(tbl, ["Статус", "Пройден"])

# При необходимости можно переключить документ в ВКР или обратно в ГОСТ на лету.
# Шифр документа — часть конфига: правим его до конвертации.
vkr = get_preset(StandardPreset.VKR_DIK_2018)
vkr.header_footer.doc_code.text = "12345.ДП26"
report = doc.convert_to_preset(vkr)
print(report)

doc.save("updated.docx")
```

### 3. Генерация и заполнение `.dotx`-шаблонов

```python
from gostwriter import Basics, build_dotx_template, open_document, presets

# Пустой шаблон .dotx строго под ГОСТ 7.32-2017 (без пустых лишних абзацев)
cfg = presets.gost_732_2017(Basics(dash="em"))
tpl_path = build_dotx_template("template_gost.dotx", cfg)

# Заполнение шаблона и сохранение как готового .docx
doc = open_document(tpl_path, cfg)
doc.add_toc()
doc.write(
    """
    # ВВЕДЕНИЕ {unnumbered}

    Отчёт собран на основе корпоративного шаблона .dotx.
    """
)
doc.save("from_template.docx")
```

---

## Разметка GWML

Для основного текста, таблиц со слияниями (`<` и `^`), формул, рисунков, сносок `<fn>` и автонумеруемых ссылок `<ref/>` используется многострочная разметка **GWML** в `doc.write(...)` (или отдельные файлы `.gw`). Справочник тегов — [api_reference.md](skills/gostwriter-authoring/references/api_reference.md) (раздел *Markup (GWML)*).

- В `.py`-скриптах структурные блоки (`add_nir_title_page`, `add_executors_list`, `add_nir_abstract`, `doc.add_toc`, `add_nir_terms`, `add_nir_abbreviations`, пользовательские Python-функции) вызывайте **напрямую в Python**, а не через теги-обёртки `<title-page data=@tp/>` / `<toc/>` / `<call/>`.
- В `doc.write(...)` внутри Python передавайте **только обычные строковые литералы `"""..."""`** — без `f`-строк, `t`-строк (`t"""..."""`) и `.format()`.

```python
import matplotlib.pyplot as plt
from gostwriter import create_document, presets

cfg = presets.gost_732_2017()
cfg.styles.derive(
    "normal", "small_text",
    name="Текст мелкий", style_id="GostSmallText", base="normal",
    run={"size_pt": 12}, para={"line_spacing": 1.0, "first_line_cm": 0.0, "space_before_pt": 2.0},
)

fig, ax = plt.subplots(figsize=(5.0, 2.2), dpi=200)
ax.bar(["Пн", "Вт", "Ср", "Чт", "Пт"], [12, 18, 15, 22, 19], color="#4a6fa5")
ax.set_ylabel("Заявок, шт.")

doc = create_document(cfg)
doc.write("""
    # Результаты пилотного запуска

    В течение рабочей недели служба поддержки обрабатывала заявки по новой схеме.
    Основные изменения процесса:

    - заявки распределяются автоматически по загрузке операторов
    - срочные обращения выделяются в отдельную очередь
    - ответ клиенту фиксируется в карточке заявки

    Сводные показатели приведены в таблице <ref tab:kpi/>.

    <table id=tab:kpi title="Показатели обработки заявок" widths="65 25 25 25 25" align="l c c c c" spacer=no>
    Показатель                         | Неделя 1 | <     | Неделя 2 | <
    ^                                  | до       | после | до       | после
    ===
    Среднее время ответа, мин          | 42       | 19    | 40       | 17
    Доля заявок, закрытых за сутки, %  | 71       | 88    | 73       | 93
    </table>
    <p style=small_text>Источник: журнал заявок службы поддержки.</p>

    Распределение заявок по дням недели показано на рисунке <ref fig:days/>.

    <figure id=fig:days src=@chart width=120>Количество заявок по дням недели</figure>
""", chart=fig)
doc.save("mini_example.docx")
```

Файлы `.gw` с шапкой конфигурации `+++ … +++` (TOML v2) и разбивкой на главы через `<include>` собираются из Python и через CLI:

```python
from gostwriter import render
render("examples/report.gw", "report.docx")
```

```bash
gostwriter check examples/report.gw
gostwriter build examples/report.gw -o report.docx [--pdf]
```

---

## Конфигурация

Внешний вид документа описывает один объект — **`DocConfig`** (`StyleConfig` — его совместимый псевдоним). Всё, что отличает ГОСТ от ВКР (и от вашего вуза), живёт в данных конфига, а не в коде вёрстки: `setup/` пишет `styles.xml`, `numbering.xml`, `sectPr`, `settings.xml` строго по конфигу, а `add_table` / `add_list` / `add_formula` … читают только `cfg.elements.*` и стили по ключу.

```text
presets.gost_732_2017(basics, amendment_right_10mm=...) ─┐
presets.vkr_dik_2018(basics) ────────────────────────────┤──►  DocConfig
глобальный пресет (~/.gostwriter/presets/*.py) / ────────┤      ├─ basics         шрифты, кегли, интервал, отступы, тире, язык
register_preset(...) / файл TOML (extends=...) ──────────┘      ├─ page           формат, поля, расстояния до колонтитулов
                                                                ├─ header_footer  номер страницы и шифр документа
                                                                ├─ word           переносы, обновление полей, сноски, галерея стилей
                                                                ├─ styles         ВСЕ абзацные, символьные и табличные стили (+ docDefaults)
                                                                ├─ numbering      схемы нумерации (заголовки, перечисления, источники)
                                                                └─ elements       как каждый элемент (таблица, список, формула…) применяет стили и тексты-метки
```

Конфиг получают **двумя способами**:

1. **Билдер пресета** — функция `fn(basics, **options) -> DocConfig`: `presets.gost_732_2017(...)`, `presets.vkr_dik_2018(...)`, `get_preset("gost_732_2017")` или любой глобально установленный пресет строкой `get_preset("my_uni")`. Свои пресеты можно подключать временно в коде (`register_preset("my_uni", fn)`) или установить глобально в `~/.gostwriter/presets/` (`GOSTWRITER_PRESETS_DIR`) командой `gostwriter-config preset add my_uni.py`; список имён — `available_presets()`, подробные метаданные (`PresetInfo`) — `list_presets()` / `get_preset_info(name)`. `Basics` — это *параметры билдера*: он один раз «разворачивает» их в конкретные значения стилей, нумерации и elements.
2. **TOML v2** — файл `extends = "<пресет>"` + только ваши отличия (`load_config(path)`), см. ниже.

Везде, где принимается конфиг (`create_document`, `open_document`, `convert_to_preset`, `build_dotx_template`), можно передать `DocConfig`, имя пресета строкой (встроенного, пользовательского или `StandardPreset`) или путь к `.toml`; `None` — `"gost_732_2017"`. Библиотека **не читает `config.toml` неявно**.

### Python: правки кодом

```python
from gostwriter import (
    Basics, ParaProps, ParagraphStyle, ParagraphStyleDef, RunProps,
    create_document, presets,
)

# 1. Пресет с базовыми величинами (ГОСТ 7.32-2017, правое поле 10 мм, тире «–»)
cfg = presets.gost_732_2017(
    Basics(font_body="Times New Roman", size_body_pt=14, line_spacing=1.5, dash="en"),
    amendment_right_10mm=True,
)

# 2. Точечная правка любого стиля: ключ-строка или член enum ParagraphStyle / CharacterStyle
cfg.styles.update("heading_1", run={"size_pt": 16}, para={"page_break_before": False})
cfg.styles.update(ParagraphStyle.TABLE_CAPTION, para={"align": "center"})

# 3. Новый стиль и назначение его элементу
cfg.styles.add("quote", ParagraphStyleDef(
    name="Цитата", style_id="GostQuote", base="normal",
    run=RunProps(italic=True), para=ParaProps(left_cm=2.0, first_line_cm=0.0),
))
cfg.elements.note.style = "quote"            # add_note() теперь пишет абзацы стилем «Цитата»
# или копия существующего стиля с изменениями (cfg.styles.remove(key) — удалить стиль):
cfg.styles.derive("example", "example_wide", name="Пример (широкий)", style_id="GostExampleWide",
                  para={"left_cm": 1.0})
cfg.elements.example.style = "example_wide"
cfg.validate()                               # ключи в elements существуют, base без циклов

# 4. Поведение элементов, страница, колонтитулы, настройки Word
cfg.elements.table.caption.label = "Табл."
cfg.elements.table.caption.label_char_style = "letter_spaced"   # разрядка метки
cfg.elements.lists.punctuation.auto = False                     # не расставлять «,» «;» «.» в перечислениях
cfg.elements.toc.heading = "ОГЛАВЛЕНИЕ"
cfg.elements.footnote.closing_paren = True
cfg.page.margins.left_mm = 25.0
cfg.word.auto_hyphenation = False

doc = create_document(cfg)
doc.add_text("Абзац цитаты.", style="quote")  # свой стиль — по ключу
doc.save("report.docx")

# 5. Сменить базовые величины, не потеряв правок: пресет пересобирается, правки накладываются заново
cfg12 = cfg.with_basics(size_body_pt=12, dash="em")
```

Шифр документа — часть `header_footer`: у ВКР он уже есть, у ГОСТ его нет (`doc_code = None`).

```python
from gostwriter import DocCodeSpec, StandardPreset, get_preset, presets

vkr = get_preset(StandardPreset.VKR_DIK_2018)
vkr.header_footer.doc_code.text = "12345.ДП26.101201109 81"

gost = presets.gost_732_2017()
gost.header_footer.page_number.where = "top"                 # номер сверху, шифр под ним
gost.header_footer.doc_code = DocCodeSpec(text="ШИФР 2026")
```

Остальные методы: `cfg.copy()` (глубокая копия), `cfg.styles.resolved(key)` (стиль с учётом цепочки `base` — для отладки), `cfg.validate()`. Справочник всех полей, ключей стилей и спецификаций элементов — в [api_reference.md](skills/gostwriter-authoring/references/api_reference.md).

### TOML v2

Файл содержит **только отличия** от пресета. Обязателен лишь `extends`; все таблицы необязательны. Эталонный образец с комментариями — [config.toml](config.toml) в корне репозитория.

```toml
extends = "gost_732_2017"            # пресет-основа (обязательно): "gost_732_2017" или "vkr"

[options]                            # параметры билдера пресета
amendment_right_10mm = true

[basics]                             # базовые величины: пересобирают стили, нумерацию и elements
size_body_pt = 14
dash = "–"                           # "em" / "en" или сам символ

[page.margins]
left_mm = 25

[word]
auto_hyphenation = false

[styles.heading_1.run]               # правка существующего стиля (ключ ищется среди абзацных, символьных, табличных)
size_pt = 16
[styles.heading_1.para]
page_break_before = false
first_line_cm = "@none"              # "@none" = None (в TOML нет null): снять отступ первой строки

[styles.quote]                       # новый ключ = новый стиль; name и style_id обязательны
name = "Цитата"
style_id = "GostQuote"
base = "normal"
[styles.quote.run]
italic = true
[styles.quote.para]
left_cm = 2.0
first_line_cm = 0.0

[elements.table.caption]
label_char_style = "letter_spaced"
[elements.note]
style = "quote"
[elements.toc]
heading = "ОГЛАВЛЕНИЕ"
```

```python
from gostwriter import create_document, dump_toml, load_config

doc = create_document("config.toml")             # путь к .toml (str или Path)
cfg = load_config("config.toml")                 # получить DocConfig, поправить кодом ...
dump_toml(cfg, "my.toml", diff_only=True)        # ... и сохранить обратно только отличия от пресета
```

Правила формата:

- **Строгие ключи.** Неизвестный ключ, неверный тип или ссылка на несуществующий стиль — `ConfigError` с точечным путём (`elements.table.caption.lable: неизвестное поле ...`), а не молчаливое игнорирование. Одна и та же проверка выполняется при `load_config`, `create_document(path)` и `gostwriter-config validate`.
- **Слияние.** Таблицы сливаются с пресетом по ключам, списки (`numbering.<ключ>.levels`, `tabs`, ...) и скаляры заменяются целиком.
- **`"@none"`** — значение `None` («не задано / снять»); **`"@delete"`** в качестве значения элемента словаря (`styles.<ключ> = "@delete"`, схема нумерации, `elements.conversion.list_style_map` ...) удаляет этот элемент из конфига пресета (ссылки на него из `elements` убирайте сами).
- **Якоря позиций.** В табуляциях и `word.default_tab` можно писать `"@body_width"`, `"@body_center"`, `"@first_line"` — они вычисляются от страницы и `basics` при записи стиля.
- **Новый стиль.** Тип задаёт `type = "paragraph"` (по умолчанию) / `"character"` / `"table"`; `name` и `style_id` обязательны.
- Список ВСЕХ ключей и значений пресета — полный дамп (см. CLI ниже).

### CLI и глобальные пользовательские пресеты (`gostwriter-config`)

Пользовательский пресет — это `.py`-файл с шапкой `PRESET` (`name`, `title`, `description`, `when_to_use`, опционально `aliases`, `base`, `options`, `instructions`, `inherit_instructions`, `templates`) и функцией `build(basics=None, **options) -> DocConfig`. Кастомный пресет может наследовать как встроенный (`"gost_732_2017"`, `"vkr"`), так и другой пользовательский пресет (включая опциональное наследование `instructions`), а в `templates` можно передать полушаблон титульного листа или блока для адаптации AI-ассистентом. После установки командой `gostwriter-config preset add ...` пресет сохраняется в `~/.gostwriter/presets/` (`GOSTWRITER_PRESETS_DIR`) и сразу доступен по строковому имени везде (`create_document("my_uni")`, `extends = "my_uni"` в TOML / `.gw`), без правки `StandardPreset`.

```bash
# Список всех доступных пресетов (встроенные + пользовательские) с метаданными
gostwriter-config presets [--json] [--all]

# Создание, проверка, установка и удаление пользовательского пресета
gostwriter-config preset init my_uni.py --name my_uni --base gost_732_2017
gostwriter-config preset validate my_uni.py
gostwriter-config preset add my_uni.py [--force]
gostwriter-config preset show my_uni [--json]
gostwriter-config preset remove my_uni

# Полный дамп итогового конфига пресета или файла (видны все ключи и значения)
gostwriter-config dump gost_732_2017 -o resolved.toml      # или: python -m gostwriter.config dump ...
gostwriter-config dump my_uni
gostwriter-config dump config.toml --diff                  # только отличия от пресета (extends)

# Загрузка и строгая проверка TOML-файла (код возврата 1 и путь к ошибочному ключу при ошибке)
gostwriter-config validate config.toml
```

### Миграция со старого API

Старый API удалён целиком: плоский `StyleConfig` (около 70 полей), `StyleConfig.gost_732_2017()` / `vkr()` / `for_preset()` / `from_toml()`, `load_config(preset=..., toml_path=...)`, kwargs `toml_path=` и `**overrides` у `create_document` / `open_document` / `build_dotx_template`, старый формат TOML (`[general]` / `[typography]` / `[presets.*]`, `default_preset`), `AbstractNumId`, `list_level_indent_dxa`. Старый TOML не конвертируется автоматически — перепишите его по образцу выше или по `gostwriter-config dump`.

| Было | Стало |
| --- | --- |
| `StyleConfig.gost_732_2017(amendment_right_10mm=True)` | `presets.gost_732_2017(Basics(), amendment_right_10mm=True)` |
| `StyleConfig.vkr()` / `StyleConfig.for_preset(p)` | `presets.vkr_dik_2018(Basics())` / `get_preset(p)` |
| `StyleConfig.from_toml(path)`, `load_config(preset=..., toml_path=...)` | `load_config(path)` (TOML v2 с `extends`) |
| `create_document(preset, toml_path="config.toml")` | `create_document("config.toml")` или `create_document(load_config("config.toml"))` |
| `create_document(preset, dash="en", ...)`, `**overrides` | `Basics(dash="en")` для билдера или `cfg.with_basics(dash="en")` |
| `create_document()` без аргументов (раньше ВКР / `config.toml` из папки) | ГОСТ 7.32-2017; `config.toml` неявно не читается |
| `open_document(path, preset=...)`, `build_dotx_template(out, preset=...)` | `open_document(path, config)`, `build_dotx_template(out, config)` |
| `convert_to_preset(doc, preset, doc_code=...)` | `convert_to_preset(doc, config)`; шифр: `cfg.header_footer.doc_code.text` |
| `cfg.preset` | `cfg.name` (`"gost_732_2017"` / `"vkr"`) |
| `cfg.font_body`, `size_body_pt`, `line_spacing`, `first_line_cm`, `dash`, `range_dash`, `language` | `cfg.basics.<то же имя>` (`cfg.dash_char` и `cfg.range_dash_char` сохранены) |
| `margin_top_mm` … `margin_right_mm`, `gutter_mm`, `page_width_mm` | `cfg.page.margins.top_mm` …, `cfg.page.margins.gutter_mm`, `cfg.page.width_mm` |
| `page_number_pos`, `doc_code` | `cfg.header_footer.page_number.where` / `.align`, `cfg.header_footer.doc_code` (`None` или `DocCodeSpec`) |
| `different_first_page_header_footer` | `cfg.page.different_first_page` |
| `auto_hyphenation`, `update_fields_on_open`, `restart_footnotes_each_page` | `cfg.word.auto_hyphenation`, `cfg.word.update_fields_on_open`, `cfg.word.restart_footnotes` |
| `h1_all_caps`, `h1_align_center`, `h1_first_line_cm` | `styles.heading_1.run.all_caps`, `.para.align`, `.para.first_line_cm` |
| `label_letter_spacing` | `elements.table.caption.label_char_style` и `elements.note.label_char_style` (`"letter_spaced"` / `None`) |
| `table_header_bold`, `size_table_pt` | `styles.table_header.run.bold`, `styles.table_body.run.size_pt` (`Basics.size_small_pt`) |
| `table_caption_align_to_table`, `table_continuation_italic` | `elements.table.caption_align_to_table`, `elements.table.continuation_italic` |
| `caption_line_spacing` | `styles.table_caption.para.line_spacing`, `styles.figure_caption.para.line_spacing` |
| `formula_space_before_pt` / `_after_pt` | `styles.formula.para.space_before_pt` / `.space_after_pt` |
| `explication_start_cm`, `_left_cm`, `_tab_symbol_cm`, `_tab_dash_cm` | `elements.formula.explication.start_cm` / `.left_cm` / `.tab_symbol_cm` / `.tab_dash_cm` (для режима `"tabs"` фактические табуляции лежат в `styles.explication.para`) |
| `size_note_pt`, `size_example_pt`, `example_bold`, `example_italic` | `styles.note.run.size_pt`, `styles.example.run.size_pt` / `.bold` / `.italic` |
| `size_footnote_pt`, `footnote_closing_paren` | `elements.footnote.size_pt`, `elements.footnote.closing_paren` |
| `code_shading_hex`, `code_borders` | `styles.code_block.para.shading`, `styles.code_block.para.borders` |
| `appendix_title_all_caps` | `elements.appendix.title_upper` (+ `styles.appendix*.run.all_caps`) |
| `toc_hanging_indent` | `styles.toc_1` … `toc_4` → `para.left_cm` / `para.first_line_cm` |
| `nested_list_cm`, `nested_list_indent_mode` | `Basics.nested_list_cm`, `Basics.nested_list_mode` |
| `list_level_indent_dxa(cfg, ilvl)`, `AbstractNumId.*` | `cfg.numbering["list_digit"].levels[ilvl].left_dxa` / `.first_line_dxa`, `.abstract_id` |
| `[typography]`, `[presets.gost_732_2017]`, `default_preset` в TOML | `extends`, `[basics]`, `[page]`, `[styles.*]`, `[elements.*]` |

Генераторы руководств и шаблонов принимают `--config PATH` (файл TOML v2 используется вместо встроенного пресета; `--dash`, `--doc-code`, `--amendment-10mm` накладываются поверх): `gost-writer-gost732 --config my.toml`.

---

## Эталонные руководства, шаблоны и CLI

В каталоге [docs/output/](docs/output/) собраны готовые артефакты, сгенерированные самой библиотекой:

- [Руководство_и_шаблон_ГОСТ_7.32-2017.docx](docs/output/Руководство_и_шаблон_ГОСТ_7.32-2017.docx) — демонстрационный отчёт-руководство по ГОСТ 7.32-2017 (титульный лист НИР, список исполнителей, реферат, термины, сокращения, таблицы, формулы, приложения А–Е).
- [Руководство_и_шаблон_ВКР.docx](docs/output/Руководство_и_шаблон_ВКР.docx) — полное практическое руководство и шаблон оформления ВКР по пособию Д. И. Дика.
- [Шаблон_ГОСТ_7.32-2017.dotx](docs/output/Шаблон_ГОСТ_7.32-2017.dotx) и [Шаблон_ВКР.dotx](docs/output/Шаблон_ВКР.dotx) — чистые настроенные шаблоны Word.

Команды пересборки (устанавливаются вместе с пакетом):

```bash
# Сборка руководства ГОСТ 7.32-2017 (опционально --update-toc / --export-pdf через MS Word;
# --config my.toml — собрать по своему конфигу TOML v2 вместо встроенного пресета)
gost-writer-gost732 --update-toc
# или: python -m generators.gost732_guide.build --update-toc

# Сборка руководства ВКР (также принимает --config PATH, --doc-code, --dash)
gost-writer-vkr --update-toc
# или: python -m generators.vkr_guide.build --update-toc

# Сборка обоих .dotx шаблонов с проверкой в Word COM
gost-writer-templates --verify-word
# или: python -m generators.templates.build_all --verify-word

# Дамп и проверка конфигурации (TOML v2)
gostwriter-config dump gost_732_2017 -o resolved.toml
gostwriter-config validate config.toml
```

---

## AI-скиллы (`skills/`)

Папка `skills/` зарегистрирована через [.agents/skills.json](.agents/skills.json) и учит AI-ассистентов автоматически выбирать нужный пресет (из встроенных и пользовательских в `~/.gostwriter/presets/`), создавать новые пресеты и корректно собирать/редактировать документы на `gostwriter`:

| Скилл | Назначение | Материалы |
| --- | --- | --- |
| [`gostwriter-preset-selector`](skills/gostwriter-preset-selector/SKILL.md) | Обнаружение всех доступных пресетов (`gostwriter-config presets --json`) и выбор подходящего строкового имени | — |
| [`gostwriter-preset-creator`](skills/gostwriter-preset-creator/SKILL.md) | Создание, валидация и глобальная установка своего `.py`-пресета с шапкой `PRESET` | [пример](skills/gostwriter-preset-creator/examples/sample_uni_preset.py) |
| [`gostwriter-authoring`](skills/gostwriter-authoring/SKILL.md) | Создание документов с нуля по выбранному пресету (по умолчанию ГОСТ 7.32-2017) | [правила ГОСТ](skills/gostwriter-authoring/references/gost_732_2017_rules.md), [правила ВКР](skills/gostwriter-authoring/references/vkr_rules.md), [API](skills/gostwriter-authoring/references/api_reference.md), [пример](skills/gostwriter-authoring/examples/create_gost_report.py) |
| [`gostwriter-document-editing`](skills/gostwriter-document-editing/SKILL.md) | Безопасное открытие `.docx`/`.dotx`, позиционная вставка, правка таблиц и конвертация | [пример](skills/gostwriter-document-editing/examples/edit_and_convert.py) |
| [`gostwriter-template-dotx`](skills/gostwriter-template-dotx/SKILL.md) | Генерация и заполнение `.dotx`-шаблонов, настройка конфига (`DocConfig`, TOML v2) | [пример](skills/gostwriter-template-dotx/examples/create_and_fill_template.py) |

---

## Система экспресс-стилей Word (36 стилей)

Галерея экспресс-стилей очищается от лишних системных стилей — в ней остаются только `Обычный` (`Normal`) и 35 специализированных стилей (ключи в `cfg.styles` — см. [api_reference.md](skills/gostwriter-authoring/references/api_reference.md)):

- **Текст и заголовки:** `Обычный`, `Абзац без отступа`, `Заголовок 1 (Раздел)`–`Заголовок 9 (Уровень 9)`, `Пункт (без заголовка)`, `Заголовок без номера`, `Заголовок вне оглавления`.
- **Перечисления и библиография:** `Перечисление (дефис)` (`1,25 см`), `Перечисление (буква)` (`1,25 см`, алфавит без `ё, з, й, о, ч, ъ, ы, ь`), `Перечисление (цифра)` (`1,25 см`; вложенные уровни `1,75 см` и далее — уровни той же нумерации), `Список источников`.
- **Таблицы, рисунки, формулы, код и спецблоки:** `Табличный`, `Табличный (шапка)`, `Таблица (название)`, `Рисунок`, `Рисунок (подпись)`, `Формула`, `Экспликация (где)`, `Код (Листинг)`, `Код (в тексте)`, `Примечание`, `Пример`, `Термин (полужирный)`, `Разрядка 1.5 пт`, `Колонтитул`, `Приложение`, `Приложение (номер)`, `Приложение (статус)`, `Приложение (заголовок)`.

---

## Структура репозитория и тесты

```text
gost-writer/
├── pyproject.toml                  # Пакет gost-writer, зависимости и CLI-точки входа
├── config.toml                     # Образец конфига TOML v2 (extends = пресет + ваши отличия); неявно не читается
├── .agents/skills.json             # Регистрация локальной папки skills/
├── src/gostwriter/
│   ├── enums.py                    # ParagraphStyle, CharacterStyle, ListKind, StandardPreset, DashStyle
│   ├── config/                     # Конфигурация v2 (DocConfig)
│   │   ├── basics.py               # Basics — базовые величины билдера пресета
│   │   ├── doc_config.py           # DocConfig: copy, with_basics, validate
│   │   ├── styles.py               # StyleSheet, ParagraphStyleDef, CharacterStyleDef, TableFormat
│   │   ├── elements.py             # cfg.elements.*: спецификации таблиц, списков, формул, НИР ...
│   │   ├── numbering.py, page.py   # Схемы нумерации; страница, колонтитулы, настройки Word
│   │   ├── presets/                # gost_732_2017, vkr_dik_2018, общий костяк, реестр и глобальное обнаружение (~/.gostwriter/presets)
│   │   ├── toml_io.py              # load_config / dump_toml (TOML v2, строгие ключи)
│   │   └── __main__.py             # CLI: gostwriter-config dump | validate | presets | preset ...
│   ├── setup/                      # Поля, settings.xml, стили, нумерация, колонтитулы
│   ├── authoring/                  # GostDocument, editor, add_text, add_list, add_table, add_formula, nir_elements
│   ├── markup/                     # GWML: парсер, автонумерация, рендер, фронтматтер .gw, CLI gostwriter
│   └── exporters/                  # Сохранение .docx/.dotx и автоматизация MS Word COM
├── generators/                     # Генераторы руководств ВКР, ГОСТ 7.32-2017 и .dotx шаблонов
├── examples/                       # Примеры .gw-разметки с фронтматтером и <include>
├── skills/                         # Навыки и примеры скриптов для AI-агентов
├── docs/
│   ├── sources/                    # Исходный ГОСТ 7.32-2017 (PDF) и учебное пособие Д. И. Дика
│   ├── reports/                    # Отчёт о расхождениях ГОСТ 7.32-2017 и ВКР
│   └── output/                     # Сгенерированные .docx руководства и .dotx шаблоны
├── assets/                         # Иллюстрации и диаграммы
├── scripts/                        # Скрипты генерации графиков и экспорта PDF
└── tests/                          # Автотесты библиотеки, .dotx, редактирования и конвертации, конфиг v2 и TOML v2
    └── golden/                     # Эталонные снимки XML (styles/numbering/settings/document) и их нормализатор
```

Запуск полного набора автотестов (в том числе сравнение XML с эталонными снимками `tests/golden`):

```bash
pytest
# или: python -m unittest discover -s tests -v
```
