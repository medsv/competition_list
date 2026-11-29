"""Проверки таблицы заявки на соответствие шаблону (правила F1–F3)."""

from openpyxl.worksheet.worksheet import Worksheet

from .config import COLUMNS, COLUMN_LETTERS, HEADER_ROW
from .helpers import is_empty, normalize
from .models import Issue


def check_format(sheet: Worksheet) -> list[Issue]:
    """Выполняет проверки F1, F2, F3."""
    issues: list[Issue] = []

    # F1: ячейка A1 не пустая (заголовок заявки).
    if is_empty(sheet["A1"].value):
        issues.append(
            Issue("F1", "ОШИБКА ФОРМАТА ТАБЛИЦЫ: Ячейка A1 пустая, название заявки отсутствует")
        )

    # F2: ячейки A4–M4 не пустые (шапка таблицы).
    empty_header = [
        letter
        for letter in COLUMN_LETTERS
        if is_empty(sheet[f"{letter}{HEADER_ROW}"].value)
    ]
    if empty_header:
        cells = ", ".join(f"{letter}{HEADER_ROW}" for letter in empty_header)
        issues.append(
            Issue(
                "F2",
                f"ОШИБКА ФОРМАТА ТАБЛИЦЫ: Ячейки {cells} (шапка таблицы) пустые",
            )
        )

    # F3: содержимое шапки должно совпадать с шаблоном.
    mismatched = [
        letter
        for letter in COLUMN_LETTERS
        if not is_empty(sheet[f"{letter}{HEADER_ROW}"].value)
        and normalize(sheet[f"{letter}{HEADER_ROW}"].value)
        != COLUMNS[letter]["normalized_full_name"]
    ]
    if mismatched:
        cells = ", ".join(f"{letter}{HEADER_ROW}" for letter in mismatched)
        issues.append(
            Issue(
                "F3",
                f"ОШИБКА ФОРМАТА ТАБЛИЦЫ: Содержимое ячеек {cells} (шапка таблицы) "
                "отличается от шаблона",
            )
        )

    return issues
