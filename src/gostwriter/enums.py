"""Перечисления стилей, параметров тире, стандартов и алфавитов ГОСТ."""

from enum import StrEnum

# 25 допустимых прописных русских букв для обозначения приложений по п. 6.17.4 ГОСТ 7.32-2017
# (исключены: Ё, З, Й, О, Ч, Ъ, Ы, Ь).
GOST_RU_LETTERS_UPPER: tuple[str, ...] = tuple("АБВГДЕЖИКЛМНОПРСТУФХЦШЩЭЮЯ")

# 24 допустимые латинские буквы для приложений по п. 6.17.4 (исключены: I, O).
GOST_LATIN_LETTERS_UPPER: tuple[str, ...] = tuple("ABCDEFGHJKLMNPQRSTUVWXYZ")


class NestedListIndentMode(StrEnum):
    """Режим отступов для вложенных уровней списков (ilvl >= 1)."""

    # Вариант А (по умолчанию, ГОСТ 7.32-2017):
    # переносы всех строк выровнены по левому полю (left=0),
    # вложенность задаётся увеличением красной строки (firstLine).
    ZERO = "zero"

    # Вариант Б («лесенка»):
    # каждый уровень сдвигает левую границу блока (left),
    # красная строка остаётся стандартной (1.25 см от нового left).
    STAIRCASE = "staircase"

    @classmethod
    def parse(cls, value: "str | NestedListIndentMode") -> "NestedListIndentMode":
        """Преобразовать строку в NestedListIndentMode."""
        if isinstance(value, cls):
            return value
        norm = str(value).strip().lower().replace("-", "_")
        if norm in {"zero", "a", "var_a", "variant_a", "gost"}:
            return cls.ZERO
        if norm in {"staircase", "b", "var_b", "variant_b", "ladder"}:
            return cls.STAIRCASE
        return cls(norm)


class DashStyle(StrEnum):
    """Вариант тире, используемый в стилях, списках и разделителях подписей."""

    EM_DASH = "\u2014"  # Длинное тире (—)
    EN_DASH = "\u2013"  # Короткое тире (–)

    @classmethod
    def parse(cls, value: "str | DashStyle") -> "DashStyle":
        """Преобразовать строковое имя или код символа в DashStyle."""
        if isinstance(value, cls):
            return value
        norm = str(value).strip().lower().replace("-", "_")
        if norm in {"em", "em_dash", "2014", "u+2014", "\u2014"}:
            return cls.EM_DASH
        if norm in {"en", "en_dash", "2013", "u+2013", "\u2013"}:
            return cls.EN_DASH
        raise ValueError(
            f"Неподдерживаемый вариант тире: {value!r}. "
            "Ожидается 'em'/'2014'/'—' или 'en'/'2013'/'–'."
        )


class PageNumberPosition(StrEnum):
    """Расположение номера страницы в колонтитулах."""

    TOP_WITH_CODE = "top_with_code"
    TOP_CENTER = "top_center"
    BOTTOM_CENTER = "bottom_center"


class StandardPreset(StrEnum):
    """Поддерживаемые нормативные пресеты оформления документов."""

    VKR_DIK_2018 = "vkr"
    GOST_732_2017 = "gost_732_2017"

    @classmethod
    def parse(cls, value: "str | StandardPreset") -> "StandardPreset":
        """Преобразовать строку в StandardPreset."""
        if isinstance(value, cls):
            return value
        norm = str(value).strip().lower().replace("-", "_")
        if norm in {"vkr", "vkr_dik", "vkr_dik_2018", "dik"}:
            return cls.VKR_DIK_2018
        if norm in {"gost", "gost_732", "gost_732_2017", "7.32_2017", "nir"}:
            return cls.GOST_732_2017
        raise ValueError(f"Неизвестный пресет стандарта: {value!r}.")


class ListKind(StrEnum):
    """Типы списков и перечислений, поддерживаемые библиотекой."""

    DASH = "dash"
    LETTER = "letter"
    DIGIT = "digit"
    BIBLIOGRAPHY = "bibliography"


class AppendixStatus(StrEnum):
    """Статус приложения по ГОСТ 7.32-2017 / ГОСТ 2.105."""

    MANDATORY = "обязательное"
    RECOMMENDED = "рекомендуемое"
    INFORMATIVE = "справочное"


class BuiltinParagraphStyle(StrEnum):
    """Встроенные системные стили Word (скрываются из панели экспресс-стилей)."""

    HEADING_1 = "Heading 1"
    HEADING_2 = "Heading 2"
    HEADING_3 = "Heading 3"
    HEADING_4 = "Heading 4"
    HEADING_5 = "Heading 5"
    HEADING_6 = "Heading 6"
    HEADING_7 = "Heading 7"
    HEADING_8 = "Heading 8"
    HEADING_9 = "Heading 9"
    TOC_1 = "toc 1"
    TOC_2 = "toc 2"
    TOC_3 = "toc 3"
    TOC_4 = "toc 4"
    FOOTNOTE_TEXT = "Footnote Text"


class ParagraphStyle(StrEnum):
    """Перечисление всех абзацных экспресс-стилей документа Word."""

    NORMAL = "Normal"
    NO_INDENT = "Абзац без отступа"
    HEADING_1 = "Заголовок 1 (Раздел)"
    HEADING_2 = "Заголовок 2 (Подраздел)"
    HEADING_3 = "Заголовок 3 (Пункт)"
    HEADING_4 = "Заголовок 4 (Подпункт)"
    HEADING_5 = "Заголовок 5 (Уровень 5)"
    HEADING_6 = "Заголовок 6 (Уровень 6)"
    HEADING_7 = "Заголовок 7 (Уровень 7)"
    HEADING_8 = "Заголовок 8 (Уровень 8)"
    HEADING_9 = "Заголовок 9 (Уровень 9)"
    POINT = "Пункт (без заголовка)"
    HEADING_UNNUMBERED = "Заголовок без номера"
    HEADING_NO_TOC = "Заголовок вне оглавления"
    TABLE_BODY = "Табличный"
    TABLE_HEADER = "Табличный (шапка)"
    TABLE_CAPTION = "Таблица (название)"
    CODE_BLOCK = "Код (Листинг)"
    LIST_DASH = "Перечисление (дефис)"
    LIST_ALPHA = "Перечисление (буква)"
    LIST_DIGIT = "Перечисление (цифра)"
    FIGURE = "Рисунок"
    FIGURE_CAPTION = "Рисунок (подпись)"
    FORMULA = "Формула"
    EXPLICATION = "Экспликация (где)"
    NOTE = "Примечание"
    EXAMPLE = "Пример"
    BIBLIOGRAPHY = "Список источников"
    APPENDIX = "Приложение"
    APPENDIX_NUM = "Приложение (номер)"
    APPENDIX_STATUS = "Приложение (статус)"
    APPENDIX_TITLE = "Приложение (заголовок)"
    HEADER = "Колонтитул"

    @property
    def display_name(self) -> str:
        """Русское отображаемое имя стиля в интерфейсе Microsoft Word."""
        if self is ParagraphStyle.NORMAL:
            return "Обычный"
        return self.value

    @property
    def style_id(self) -> str:
        """Устойчивый ASCII styleId в XML word/styles.xml."""
        return PARAGRAPH_STYLE_IDS[self]


class CharacterStyle(StrEnum):
    """Перечисление всех строковых (символьных) экспресс-стилей документа Word."""

    INLINE_CODE = "Код (в тексте)"
    LETTER_SPACED = "Разрядка 1.5 пт"
    TERM_BOLD = "Термин (полужирный)"

    @property
    def style_id(self) -> str:
        """Устойчивый ASCII styleId в XML word/styles.xml."""
        return CHARACTER_STYLE_IDS[self]


PARAGRAPH_STYLE_IDS: dict[ParagraphStyle, str] = {
    ParagraphStyle.NORMAL: "Normal",
    ParagraphStyle.NO_INDENT: "GostNoIndent",
    ParagraphStyle.HEADING_1: "GostH1",
    ParagraphStyle.HEADING_2: "GostH2",
    ParagraphStyle.HEADING_3: "GostH3",
    ParagraphStyle.HEADING_4: "GostH4",
    ParagraphStyle.HEADING_5: "GostH5",
    ParagraphStyle.HEADING_6: "GostH6",
    ParagraphStyle.HEADING_7: "GostH7",
    ParagraphStyle.HEADING_8: "GostH8",
    ParagraphStyle.HEADING_9: "GostH9",
    ParagraphStyle.POINT: "GostPoint",
    ParagraphStyle.HEADING_UNNUMBERED: "GostH1Unnum",
    ParagraphStyle.HEADING_NO_TOC: "GostH1NoToc",
    ParagraphStyle.TABLE_BODY: "GostTable",
    ParagraphStyle.TABLE_HEADER: "GostTableHdr",
    ParagraphStyle.TABLE_CAPTION: "GostTableCap",
    ParagraphStyle.CODE_BLOCK: "GostCode",
    ParagraphStyle.LIST_DASH: "GostListDash",
    ParagraphStyle.LIST_ALPHA: "GostListAlpha",
    ParagraphStyle.LIST_DIGIT: "GostListDigit",
    ParagraphStyle.FIGURE: "GostFig",
    ParagraphStyle.FIGURE_CAPTION: "GostFigCap",
    ParagraphStyle.FORMULA: "GostFormula",
    ParagraphStyle.EXPLICATION: "GostExpl",
    ParagraphStyle.NOTE: "GostNote",
    ParagraphStyle.EXAMPLE: "GostExample",
    ParagraphStyle.BIBLIOGRAPHY: "GostBib",
    ParagraphStyle.APPENDIX: "GostApp",
    ParagraphStyle.APPENDIX_NUM: "GostAppNum",
    ParagraphStyle.APPENDIX_STATUS: "GostAppStatus",
    ParagraphStyle.APPENDIX_TITLE: "GostAppTitle",
    ParagraphStyle.HEADER: "GostHeader",
}

CHARACTER_STYLE_IDS: dict[CharacterStyle, str] = {
    CharacterStyle.INLINE_CODE: "GostInlineCode",
    CharacterStyle.LETTER_SPACED: "GostSpaced",
    CharacterStyle.TERM_BOLD: "GostTermBold",
}
