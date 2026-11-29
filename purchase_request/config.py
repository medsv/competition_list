"""Константы формата заявки: колонки, границы таблицы, пути к ресурсам."""

from pathlib import Path

from .helpers import normalize

MODULE_DIR = Path(__file__).resolve().parent

# Шаблон заявки и справочник единиц измерения лежат рядом с модулем.
TEMPLATE_PATH = MODULE_DIR / "templates" / "Форма_заявки.xlsx"
UNITS_CSV_PATH = MODULE_DIR / "Единицы_измерения.csv"

# Геометрия таблицы заявки.
HEADER_ROW = 4          # строка шапки таблицы
FIRST_DATA_ROW = 5      # первая строка данных (после шапки)
FIRST_COL = "A"
LAST_COL = "M"
COLUMN_LETTERS = [chr(code) for code in range(ord("A"), ord("M") + 1)]

# Столбец ошибок.
ERRORS_COL = "N"
ERRORS_HEADER = "Ошибки"

# Исходные наименования колонок (A..M) по ТЗ.
_FULL_NAMES = {
    "A": "ID уникальный идентификатор позиции",
    "B": "Этап работ / № спецификации по договору",
    "C": "Шифр РД",
    "D": "Поз. по спецификации",
    "E": "Наименование и техническая характеристика",
    "F": "Тип, марка, обозначение документа, опросного листа",
    "G": "Код оборудования, изделия, материала",
    "H": "Завод-изготовитель из проекта",
    "I": "Ед. изм.",
    "J": "Кол-во",
    "K": "Примечания",
    "L": "Необходимая дата поставки на объект дд.мм.гг",
    "M": "Заявка в 1Ф на закупку",
}

_SHORT_NAMES = {
    "A": "ID",
    "B": "Этап работ",
    "C": "Шифр РД",
    "D": "Поз. РД",
    "E": "Наименование",
    "F": "Марка",
    "G": "Код",
    "H": "Завод",
    "I": "Ед. изм.",
    "J": "Кол-во",
    "K": "Примечания",
    "L": "Дата поставки",
    "M": "ЗЗ в 1Ф",
}

COLUMNS: dict[str, dict[str, object]] = {
    letter: {
        "number": index,
        "full_name": _FULL_NAMES[letter],
        "normalized_full_name": normalize(_FULL_NAMES[letter]),
        "short_name": _SHORT_NAMES[letter],
    }
    for index, letter in enumerate(COLUMN_LETTERS, start=1)
}

# Обязательные поля позиции (проверка P1).
POSITION_REQUIRED_COLUMNS = ["A", "B", "C", "D", "I", "J", "L", "M"]

# Колонки, допустимые к заполнению в Заголовке (проверка H1).
HEADER_ALLOWED_COLUMNS = {"E", "K"}

# Связка полей для поиска дубликатов позиций.
DUPLICATE_KEY_COLUMNS = ["B", "C", "D", "E", "F", "G", "H"]
