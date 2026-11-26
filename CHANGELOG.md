# Changelog

## 0.3.0 — 2026-11-26

### Добавлено
- **Разметка GWML (`gostwriter.markup`):**
  - Метод `GostDocument.write(markup, *, base_dir=None, **objects)` для декларативной многострочной разметки внутри Python (включая `t-string` PEP 750 на Python 3.14+ и сохранение совместимости с Python 3.11+).
  - Блочный синтаксис: заголовки `#`..`#########` с `{unnumbered}` и `{no-toc}`, абзацы и `<p style= align=>`, `<point>`, списки `-` / `а)` / `1)` с произвольной вложенностью, `<sources>`, `<note>`, `<example>`, `<code>`, `<toc/>`, `<pagebreak/>`.
  - Таблицы `<table>` с маркерами слияния `<` и `^` в шапке и теле, ширинами со звёздочкой `*`, `rows=@obj`, `<notes>`.
  - Рисунки `<figure>` с `src` как путём, `matplotlib.figure.Figure` (без импорта `matplotlib` в `markup`) или `callable(path)`, дочерними `<legend>` и `<note>`.
  - Формулы `<formula omml=@expr/>` с экспликацией `<where>`, приложения `<appendix>`, выноски `<callout>`, пользовательские блоки `<call fn=@fn/>` и НИР-теги (`<title-page>`, `<executors>`, `<abstract>`, `<terms>`, `<abbreviations>`).
  - Автонумерация (`MarkupSpec`: режимы `"continuous"` и `"by_section"`, приложения `А.1`, перенос состояния между вызовами `write()`), перекрёстные ссылки `<ref id/>` вперёд и назад, сноски `<fn>` в любом месте абзаца, типографское тире (` -- ` и `1--5`).
  - Отдельные файлы `.gw`: фронтматтер `+++ … +++` (TOML v2), рекурсивный `<include>`, функция `gostwriter.render()`, CLI `gostwriter build` (с `--pdf`) и `gostwriter check` (`gostwriter` / `python -m gostwriter.markup`).
- **Конфигурация v2 (`gostwriter.config`):**
  - Единый объект `DocConfig` (`Basics`, `StyleSheet`, `Elements`, `PageConfig`, `HeaderFooterSpec`, `WordSettings`, `NumberingDef`) и билдеры `presets.gost_732_2017()` / `presets.vkr_dik_2018()`.
  - Интроспективный формат TOML v2 (`load_config`, `dump_toml`, `extends = ...`, `"@none"`, `"@delete"`, строгая валидация с точечным путём `ConfigError`) и CLI `gostwriter-config` (`dump`, `validate`).
- **Тесты и документация:**
  - Golden-снапшоты OPC/XML и побайтная XML-эквивалентность GWML для кейсов `mini` и `kitchen`.
  - Обновлённый `README.md`, справочник `skills/gostwriter-authoring/references/api_reference.md`, примеры `scripts/mini_example_gwml.py` и `examples/report.gw`.

## 0.2.0

- Ядро стилизации, авторский API (`GostDocument`, `add_*`), неразрушающее редактирование, конвертация пресетов, генераторы руководств и `.dotx`-шаблонов, экспорт PDF через MS Word COM.
