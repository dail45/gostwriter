# word_style — Библиотека и генераторы документов Word по ГОСТ 7.32-2017 и ВКР

Python-библиотека (`src/word_style`) и набор генераторов (`generators/`) для программной сборки документов (`.docx`) и чистых шаблонов (`.dotx`) Microsoft Word с готовой системой экспресс-стилей, многоуровневой нумерацией, OMML-формулами, ГОСТ-таблицами, иллюстрациями и постраничными сносками.

## Структура проекта

```text
WORD_STYLE/
├── pyproject.toml                        # Конфигурация распространяемого пакета word-style
├── config.toml                           # Настройки тире (em/en dash), типографики и пресетов
├── requirements.txt                      # Зависимости Python
├── README.md                             # Документация библиотеки и генераторов
│
├── src/word_style/                       # Ядро Python-библиотеки
│   ├── __init__.py                       # Публичный API библиотеки
│   ├── config.py                         # StyleConfig, DashStyle, загрузка из config.toml
│   ├── enums.py                          # ParagraphStyle, CharacterStyle, ListKind, StandardPreset, AppendixStatus
│   ├── setup/                            # Настройка страницы, word/settings.xml, стилей, нумерации, колонтитулов
│   ├── authoring/                        # API автонаписания и редактирования: GostDocument, editor, add_*, nir_elements
│   └── exporters/                        # Создание и сохранение .docx, .dotx и обновление полей через Word COM
│
├── skills/                               # Навыки (Antigravity skills) для генерации, редактирования и .dotx (по умолчанию ГОСТ 7.32-2017)
│   ├── word-gost-authoring/              # Создание документов с нуля по ГОСТ 7.32-2017 / ВКР
│   ├── word-document-editing/            # Безопасное открытие, вставка в любом месте и перевод в пресет
│   └── word-template-dotx/               # Генерация и заполнение шаблонов .dotx + настройка config.toml
│
├── .agents/skills.json                   # Подключение локальной папки skills/ для AI-ассистента
│
├── generators/                           # Генераторы эталонных руководств и шаблонов проекта
│   ├── paths.py                          # Стандартные пути к assets/ и docs/output/
│   ├── vkr_guide/                        # Сборка docs/output/Руководство_и_шаблон_ВКР.docx
│   ├── gost732_guide/                    # Сборка docs/output/Руководство_и_шаблон_ГОСТ_7.32-2017.docx
│   └── templates/                        # Сборка Шаблон_ВКР.dotx и Шаблон_ГОСТ_7.32-2017.dotx
│
├── docs/                                 # Все документы, исходники и результаты сборки
│   ├── sources/                          # Исходный ГОСТ 7.32-2017 (PDF) и учебное пособие Д.И. Дика
│   ├── reports/                          # Аналитический отчёт о расхождениях ГОСТ 7.32-2017 и ВКР
│   └── output/                           # Сгенерированные .docx руководства и .dotx шаблоны
│
├── assets/                               # Схемы и диаграммы (matplotlib + иллюстрации)
├── scripts/                              # Вспомогательные скрипты (generate_charts.py, update_and_export_pdf.ps1)
└── tests/                                # Модульные и интеграционные автотесты
```

## Быстрый старт

### 1. Использование как библиотеки в Python

```python
from word_style import (
    CharacterStyle,
    ParagraphStyle,
    Span,
    StandardPreset,
    add_dash_list,
    add_digit_list,
    add_heading,
    add_letter_list,
    add_nested_digit_list,
    add_text,
    create_document,
)

# Создание документа строго по пресету ГОСТ 7.32-2017 (поддерживается и StandardPreset.VKR_DIK_2018)
doc = create_document(preset=StandardPreset.GOST_732_2017)

add_heading(doc, "Анализ требований стандарта", level=1)
add_text(
    doc,
    [
        "Основной текст оформляется стилем ",
        Span("Обычный", style=CharacterStyle.TERM_BOLD),
        " и вставками ",
        Span("word_style", style=CharacterStyle.INLINE_CODE),
        ".",
    ],
    style=ParagraphStyle.NORMAL,
)

# Все функции списков внутри вызывают add_text() с соответствующим стилем ParagraphStyle
add_dash_list(doc, ["элемент с тире из config.toml (em dash по умолчанию)", "второй элемент"], auto_punctuate=True)
add_digit_list(doc, ["самостоятельное цифровое перечисление 1-го уровня (1,25 см)", "второй пункт"])
add_letter_list(doc, ["пункт а)", "пункт б), раскрываемый ниже:"])
add_nested_digit_list(doc, ["вложенное цифровое перечисление (1,75 см)", "второй подпункт"])

doc.save("my_report.docx")       # либо doc.save("my_template.dotx")
```

### 2. Открытие, редактирование в любом месте и конвертация в ГОСТ / ВКР

```python
from word_style import StandardPreset, append_table_row, open_document, set_table_cell

# Безопасное открытие .docx / .dotx с переводом в ГОСТ 7.32-2017 без потери таблиц, сносок и альбомных секций
doc = open_document("existing.docx", preset=StandardPreset.GOST_732_2017, apply_preset=True, restyle_tables=True)

doc.fill_placeholders({"AUTHOR": "Иванов И.И.", "YEAR": "2026"})

with doc.insert_after("Первый абзац."):
    doc.add_digit_list(["Добавленный пункт 1", "Добавленный пункт 2"], auto_punctuate=True)

with doc.insert_at_section_end("Основная часть"):
    doc.add_note("Итоговое примечание в конце раздела.")

tbl = doc.find_table(header_contains="Наименование")
set_table_cell(tbl, 1, 1, "Обновлено")
append_table_row(tbl, ["Новый параметр", "Готово"])

doc.convert_to_preset(StandardPreset.VKR_DIK_2018)  # или обратно в GOST_732_2017
doc.save("updated.docx")
```

### 3. AI-скиллы (`skills/`)

В папке `skills/` (подключённой через [.agents/skills.json](.agents/skills.json)) находятся готовые инструкции, справочники API и исполняемые примеры для AI-агентов:
- `word-gost-authoring` — написание Python-скриптов для создания документов с нуля (**по умолчанию используется пресет `StandardPreset.GOST_732_2017`**, а пресет ВКР по Дику применяется только по явному запросу);
- `word-document-editing` — неразрушающее открытие существующих `.docx` / `.dotx`, позиционная вставка (`insert_before`, `insert_after`, `insert_at_section_end`), замена текста и конвертация;
- `word-template-dotx` — создание и заполнение чистых `.dotx`-шаблонов и настройка `config.toml`.

### 4. Настройка `config.toml`

В файле [config.toml](config.toml) настраиваются параметры без правки кода:
- `dash = "em"` (`\u2014`, `—`) или `"en"` (`\u2013`, `–`) — единый вариант тире для маркеров списков, подписей таблиц, рисунков, примечаний, примеров и экспликаций формул;
- поля страницы, шрифты, кегли, отступы списков (`1.25 см` и `1.75 см`), автопереносы и пресеты `vkr` / `gost_732_2017`.

### 5. Пересборка руководств и `.dotx` шаблонов

```bash
# 1. Руководство и шаблон ВКР (в docs/output/Руководство_и_шаблон_ВКР.docx)
python -m generators.vkr_guide.build --update-toc

# 2. Руководство и шаблон ГОСТ 7.32-2017 (в docs/output/Руководство_и_шаблон_ГОСТ_7.32-2017.docx)
python -m generators.gost732_guide.build --update-toc

# 3. Оба чистых .dotx шаблона (Шаблон_ВКР.dotx и Шаблон_ГОСТ_7.32-2017.dotx) с проверкой через Word
python -m generators.templates.build_all --verify-word
```

### 6. Запуск автотестов

```bash
python -m unittest discover -s tests -v
```

## Настроенные экспресс-стили Word (37 стилей)

В галерее экспресс-стилей Word оставлены только базовый стиль `Обычный` (`Normal`) и `36` пользовательских стилей:
- **Текст и заголовки:** `Обычный`, `Абзац без отступа`, `Заголовок 1 (Раздел)`–`Заголовок 9 (Уровень 9)`, `Пункт (без заголовка)`, `Заголовок без номера`, `Заголовок вне оглавления`.
- **Перечисления и списки:** `Перечисление (дефис)` (`1,25 см`), `Перечисление (буква)` (`1,25 см`, с пропуском запрещённых `ё, з, й, о, ч, ъ, ы, ь`), `Перечисление (цифра)` (`1,25 см`, 1-й уровень), `Перечисление (влож. цифра)` (`1,75 см`, 2-й уровень), `Список источников`.
- **Таблицы, рисунки, формулы, код и спецблоки:** `Табличный`, `Табличный (шапка)`, `Таблица (название)`, `Рисунок`, `Рисунок (подпись)`, `Формула`, `Экспликация (где)`, `Код (Листинг)`, `Код (в тексте)`, `Примечание`, `Пример`, `Термин (полужирный)`, `Разрядка 1.5 пт`, `Колонтитул`, `Приложение`, `Приложение (номер)`, `Приложение (статус)`, `Приложение (заголовок)`.
