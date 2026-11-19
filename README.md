# GostWriter (`gost-writer`)

[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![GitHub Repository](https://img.shields.io/badge/GitHub-dail45%2Fgost--writer-181717.svg?logo=github)](https://github.com/dail45/gost-writer)

**GostWriter** — Python-библиотека (`gostwriter`), набор генераторов эталонных документов и коллекция AI-скиллов для программной вёрстки, неразрушающего редактирования и нормоконтроля документов Microsoft Word (`.docx` и `.dotx`) по **ГОСТ 7.32-2017** (отчёты о НИР) и методическому пособию **ВКР Д. И. Дика (2018)**.

> **Идея названия:** *Ghostwriter* (невидимый соавтор) $\rightarrow$ **GostWriter** (твой персональный помощник, который берёт на себя всю боль ГОСТа, стандартов оформления и нормоконтроля).  
> **Репозиторий:** [`https://github.com/dail45/gost-writer`](https://github.com/dail45/gost-writer)  
> **Пакет:** `gost-writer` | **Импорт:** `import gostwriter`

---

## Зачем нужен GostWriter

Оформление отчётов о НИР, пояснительных записок и ВКР вручную или обычным `python-docx` ломается на деталях стандарта: многоуровневая нумерация сбрасывается и перемешивается, Word «разрезает» плейсхолдеры по разным XML-прогонам (`<w:r>`), таблицы рвутся без повтора шапки, подписи растягиваются или выравниваются неверно, а попытка перевести существующий черновик под ГОСТ затирает списки и сноски.

**GostWriter** решает это на уровне чистого OOXML и высокоуровневого Python API:

- **Два нормативных пресета из коробки:** `StandardPreset.GOST_732_2017` (включая опциональную Поправку ИУС № 12-2018 для правого поля `10 мм`) и `StandardPreset.VKR_DIK_2018`.
- **Единая система 37 экспресс-стилей Word:** перечисления `ParagraphStyle` и `CharacterStyle` со стабильными ASCII `styleId`, скрытием лишних встроенных стилей галереи и отдельными стилями для обычного (`1,25 см`) и вложенного (`1,75 см`) цифрового перечисления.
- **Соблюдение типографики ГОСТ 7.32-2017:** автоматический пропуск запрещённых букв `ё, з, й, о, ч, ъ, ы, ь` в перечислениях (при >7 пунктах), валидация кодов приложений (`А`–`Я` без запрещённых букв и латиницы `I, O`), централизованная настройка тире (`em dash —` по умолчанию или `en dash –` через `config.toml`), расстановка автопереносов.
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
| Нумерация страниц | Внизу по центру (`bottom_center`), без кода в колонтитуле | Вверху справа вместе с обозначением документа (`top_with_code`) |
| Заголовки разделов (Уровень 1) | С абзацного отступа `1,25 см`, строчными (кроме спецзаголовков) | По центру, `ALL CAPS`, отступ `0 см` |
| Разрядка «Т а б л и ц а» / «П р и м е ч а н и е» | Отключена (`label_letter_spacing = False`) | Включена `1,5 пт` (`label_letter_spacing = True`) |
| Шапка таблиц / слово «Пример» | Обычное начертание (`12 пт` / `14 пт`) | Полужирное / полужирный курсив |
| Интервалы вокруг формул / «где …» | `14 пт` до/после; «где» с отступа `1,25 см` | `6 пт` до/после; «где» от края полосы `0 см` |
| Блоки листингов кода | Без рамки и заливки | Светло-серая заливка `#F7F7F7` и рамка |
| Нумерация сносок | Верхний индекс без скобки (`footnote_closing_paren = False`) | Верхний индекс со скобкой `)` (`footnote_closing_paren = True`) |
| Заголовки приложений | Статус прямой полужирный; название строчными | Статус курсив; название `ALL CAPS` |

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

```python
from gostwriter import (
    AppendixStatus,
    CharacterStyle,
    Span,
    StandardPreset,
    create_document,
    omml_frac,
    omml_run,
)

# По стандарту создаём отчёт строго по ГОСТ 7.32-2017
# (для ВКР по методичке Дика передайте StandardPreset.VKR_DIK_2018)
doc = create_document(StandardPreset.GOST_732_2017)

doc.add_toc()
doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False, in_toc=True)
doc.add_text("Вводный абзац автоматически оформляется шрифтом Times New Roman 14 пт с отступом 1,25 см.")

doc.add_heading("1 Аналитическая часть", level=1)
p = doc.add_text([
    "Модуль ",
    Span("gostwriter.editor", style=CharacterStyle.INLINE_CODE),
    " поддерживает ",
    Span("неразрушающее редактирование", style=CharacterStyle.TERM_BOLD),
    ".",
])
doc.add_footnote(p, "В пресете ГОСТ 7.32-2017 сноска оформляется без закрывающей скобки.")

doc.add_dash_list(["первый элемент перечисления", "второй элемент"], auto_punctuate=True)
doc.add_digit_list(["пункт с отступом 1,25 см", "следующий пункт с подпунктами:"], auto_punctuate=True)
doc.add_nested_digit_list(["вложенный пункт с отступом 1,75 см"])

# headers — список строк шапки; сумма ширин граф <= 165.0 мм для ГОСТ 7.32-2017
doc.add_table(
    [["Метрика", "Значение"]],
    [["Полоса набора", "165,0 мм"], ["Межстрочный интервал", "1,5"]],
    [85.0, 80.0],
    caption_num="1",
    caption_title="Основные параметры страницы",
)

formula = omml_run("K = ") + omml_frac(omml_run("A"), omml_run("B"))
doc.add_formula(
    formula,
    number_str="1",
    explication=[("A", "целевой показатель"), ("B", "базовое значение")],
)

doc.add_appendix_heading("А", AppendixStatus.INFORMATIVE, "Дополнительные материалы")
doc.add_text("Текст приложения.")

doc.save("report_gost.docx")
```

### 2. Неразрушающее открытие, вставка в любом месте и конвертация пресетов

`open_document` сохраняет существующие списки, сноски, формулы, рисунки, альбомные секции и безрамочные таблицы (даже при включённом `restyle_tables=True`):

```python
from gostwriter import StandardPreset, append_table_row, open_document, set_table_cell

# Открываем произвольный черновик .docx (или шаблон .dotx) с переводом в ГОСТ 7.32-2017
doc = open_document(
    "draft.docx",
    preset=StandardPreset.GOST_732_2017,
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

# При необходимости можно переключить документ в ВКР или обратно в ГОСТ на лету
report = doc.convert_to_preset(StandardPreset.VKR_DIK_2018, doc_code="12345.ДП26")
print(report)

doc.save("updated.docx")
```

### 3. Генерация и заполнение `.dotx`-шаблонов

```python
from gostwriter import DashStyle, StandardPreset, build_dotx_template, open_document

# Пустой шаблон .dotx строго под ГОСТ 7.32-2017 (без пустых лишних абзацев)
tpl_path = build_dotx_template(
    "template_gost.dotx",
    preset=StandardPreset.GOST_732_2017,
    dash=DashStyle.EM_DASH,
)

# Заполнение шаблона и сохранение как готового .docx
doc = open_document(tpl_path, preset=StandardPreset.GOST_732_2017)
doc.add_heading("ВВЕДЕНИЕ", level=1, numbered=False)
doc.add_text("Отчёт собран на основе корпоративного шаблона .dotx.")
doc.save("from_template.docx")
```

---

## Конфигурация через `config.toml`

Файл [config.toml](config.toml) позволяет менять типографику и параметры пресетов без правки исходного кода:

- `dash = "em"` (`\u2014`, `—`, по умолчанию) или `"en"` (`\u2013`, `–`) — единый символ тире для маркированных списков (`LIST_DASH`), подписей таблиц и рисунков, примечаний, примеров, экспликаций формул и словарей терминов.
- `range_dash = "en"` — короткое тире для числовых диапазонов без единиц измерения (`1–14`, `[1]–[4]`).
- Секции `[typography]`, `[presets.gost_732_2017]` и `[presets.vkr]` — поля страницы, шрифты (`Times New Roman`, `Courier New`), кегли, абзацные отступы (`1.25 см`, `1.75 см`), параметры автопереносов и обновление полей при открытии.

Загрузка с явным конфигом:

```python
doc = create_document(StandardPreset.GOST_732_2017, toml_path="config.toml")
```

---

## Эталонные руководства, шаблоны и CLI

В каталоге [docs/output/](docs/output/) собраны готовые артефакты, сгенерированные самой библиотекой:

- [Руководство_и_шаблон_ГОСТ_7.32-2017.docx](docs/output/Руководство_и_шаблон_ГОСТ_7.32-2017.docx) — демонстрационный отчёт-руководство по ГОСТ 7.32-2017 (титульный лист НИР, список исполнителей, реферат, термины, сокращения, таблицы, формулы, приложения А–Е).
- [Руководство_и_шаблон_ВКР.docx](docs/output/Руководство_и_шаблон_ВКР.docx) — полное практическое руководство и шаблон оформления ВКР по пособию Д. И. Дика.
- [Шаблон_ГОСТ_7.32-2017.dotx](docs/output/Шаблон_ГОСТ_7.32-2017.dotx) и [Шаблон_ВКР.dotx](docs/output/Шаблон_ВКР.dotx) — чистые настроенные шаблоны Word.

Команды пересборки (устанавливаются вместе с пакетом):

```bash
# Сборка руководства ГОСТ 7.32-2017 (опционально --update-toc / --export-pdf через MS Word)
gost-writer-gost732 --update-toc
# или: python -m generators.gost732_guide.build --update-toc

# Сборка руководства ВКР
gost-writer-vkr --update-toc
# или: python -m generators.vkr_guide.build --update-toc

# Сборка обоих .dotx шаблонов с проверкой в Word COM
gost-writer-templates --verify-word
# или: python -m generators.templates.build_all --verify-word
```

---

## AI-скиллы (`skills/`)

Папка `skills/` зарегистрирована через [.agents/skills.json](.agents/skills.json) и учит AI-ассистентов корректно писать Python-скрипты на `gostwriter` (**по умолчанию всегда выбирается `StandardPreset.GOST_732_2017`**, а пресет ВКР используется только при явном запросе):

| Скилл | Назначение | Материалы |
| --- | --- | --- |
| [`gostwriter-authoring`](skills/gostwriter-authoring/SKILL.md) | Создание документов с нуля по ГОСТ 7.32-2017 / ВКР | [правила ГОСТ](skills/gostwriter-authoring/references/gost_732_2017_rules.md), [правила ВКР](skills/gostwriter-authoring/references/vkr_rules.md), [API](skills/gostwriter-authoring/references/api_reference.md), [пример](skills/gostwriter-authoring/examples/create_gost_report.py) |
| [`gostwriter-document-editing`](skills/gostwriter-document-editing/SKILL.md) | Безопасное открытие `.docx`/`.dotx`, позиционная вставка, правка таблиц и конвертация | [пример](skills/gostwriter-document-editing/examples/edit_and_convert.py) |
| [`gostwriter-template-dotx`](skills/gostwriter-template-dotx/SKILL.md) | Генерация и заполнение `.dotx`-шаблонов, настройка `config.toml` | [пример](skills/gostwriter-template-dotx/examples/create_and_fill_template.py) |

---

## Система экспресс-стилей Word (37 стилей)

Галерея экспресс-стилей очищается от лишних системных стилей — в ней остаются только `Обычный` (`Normal`) и 36 специализированных стилей:

- **Текст и заголовки:** `Обычный`, `Абзац без отступа`, `Заголовок 1 (Раздел)`–`Заголовок 9 (Уровень 9)`, `Пункт (без заголовка)`, `Заголовок без номера`, `Заголовок вне оглавления`.
- **Перечисления и библиография:** `Перечисление (дефис)` (`1,25 см`), `Перечисление (буква)` (`1,25 см`, алфавит без `ё, з, й, о, ч, ъ, ы, ь`), `Перечисление (цифра)` (`1,25 см`), `Перечисление (влож. цифра)` (`1,75 см`), `Список источников`.
- **Таблицы, рисунки, формулы, код и спецблоки:** `Табличный`, `Табличный (шапка)`, `Таблица (название)`, `Рисунок`, `Рисунок (подпись)`, `Формула`, `Экспликация (где)`, `Код (Листинг)`, `Код (в тексте)`, `Примечание`, `Пример`, `Термин (полужирный)`, `Разрядка 1.5 пт`, `Колонтитул`, `Приложение`, `Приложение (номер)`, `Приложение (статус)`, `Приложение (заголовок)`.

---

## Структура репозитория и тесты

```text
gost-writer/
├── pyproject.toml                  # Пакет gost-writer, зависимости и CLI-точки входа
├── config.toml                     # Конфигурация тире, типографики и пресетов
├── .agents/skills.json             # Регистрация локальной папки skills/
├── src/gostwriter/
│   ├── enums.py                    # ParagraphStyle, CharacterStyle, ListKind, StandardPreset, DashStyle
│   ├── config.py                   # StyleConfig и загрузка config.toml
│   ├── setup/                      # Поля, settings.xml, стили, нумерация, колонтитулы
│   ├── authoring/                  # GostDocument, editor, add_text, add_list, add_table, add_formula, nir_elements
│   └── exporters/                  # Сохранение .docx/.dotx и автоматизация MS Word COM
├── generators/                     # Генераторы руководств ВКР, ГОСТ 7.32-2017 и .dotx шаблонов
├── skills/                         # Навыки и примеры скриптов для AI-агентов
├── docs/
│   ├── sources/                    # Исходный ГОСТ 7.32-2017 (PDF) и учебное пособие Д. И. Дика
│   ├── reports/                    # Отчёт о расхождениях ГОСТ 7.32-2017 и ВКР
│   └── output/                     # Сгенерированные .docx руководства и .dotx шаблоны
├── assets/                         # Иллюстрации и диаграммы
├── scripts/                        # Скрипты генерации графиков и экспорта PDF
└── tests/                          # Автотесты библиотеки, .dotx, редактирования и конвертации
```

Запуск полного набора автотестов (14 модульных и интеграционных тестов):

```bash
pytest
# или: python -m unittest discover -s tests -v
```
