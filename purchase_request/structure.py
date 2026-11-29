"""Работа со структурой таблицы: пустые строки и границы (правила E1, T1)."""

from collections.abc import Collection

from openpyxl.worksheet.worksheet import Worksheet

from .config import COLUMN_LETTERS, HEADER_ROW
from .helpers import format_rows, is_empty
from .models import Issue


def find_empty_rows(
    sheet: Worksheet, exclude_rows: Collection[int] = ()
) -> list[int]:
    """Возвращает номера строк, в которых все ячейки A–M пустые (правило E1).

    Строки из ``exclude_rows`` (например, затронутые объединёнными ячейками)
    не считаются пустыми и не удаляются.
    """
    excluded = set(exclude_rows)
    empty_rows: list[int] = []
    for row in range(HEADER_ROW + 1, sheet.max_row + 1):
        if row in excluded:
            continue
        values = [sheet[f"{letter}{row}"].value for letter in COLUMN_LETTERS]
        if all(is_empty(value) for value in values):
            empty_rows.append(row)
    return empty_rows


def remove_empty_rows(
    sheet: Worksheet, exclude_rows: Collection[int] = ()
) -> tuple[list[int], str | None]:
    """Удаляет пустые строки и возвращает их исходные номера.

    Возвращает (номера строк, сообщение для вывода или None).
    """
    empty_rows = find_empty_rows(sheet, exclude_rows)
    if not empty_rows:
        return [], None

    # Удаляем снизу вверх, чтобы не сбивать нумерацию оставшихся строк.
    for row in reversed(empty_rows):
        sheet.delete_rows(row, 1)

    message = f"Удалены пустые строки: {format_rows(empty_rows)}"
    return empty_rows, message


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
