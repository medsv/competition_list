"""Работа со структурой таблицы: границы таблицы (правило T1)."""

from openpyxl.worksheet.worksheet import Worksheet

from .config import HEADER_ROW
from .helpers import is_empty
from .models import Issue


def determine_bounds(sheet: Worksheet) -> tuple[int, int] | None:
    """Определяет первую и последнюю строки таблицы (правило T1).

    Последняя строка — последняя, где хотя бы A или E не пустые.
    Возвращает (первая, последняя) или None, если таблица пустая.
    """
    last_row = HEADER_ROW
    for row in range(HEADER_ROW + 1, sheet.max_row + 1):
        a_value = sheet[f"A{row}"].value
        e_value = sheet[f"E{row}"].value
        if not (is_empty(a_value) and is_empty(e_value)):
            last_row = row

    if last_row <= HEADER_ROW:
        return None
    return HEADER_ROW + 1, last_row


def check_bounds(bounds: tuple[int, int] | None) -> list[Issue]:
    """Формирует ошибку T1, если таблица пустая."""
    if bounds is None:
        return [Issue("T1", "ОШИБКА СТРУКТУРЫ ТАБЛИЦЫ: Таблица пустая")]
    return []
