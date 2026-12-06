"""Работа со структурой таблицы: границы таблицы (правило T1)."""

from openpyxl.worksheet.worksheet import Worksheet

from .config import BOUNDARY_COLUMNS, BOUNDARY_GAP, HEADER_ROW
from .helpers import is_empty
from .models import Issue


def _is_filled_row(sheet: Worksheet, row: int) -> bool:
    """Строка «заполнена», если обе ячейки BOUNDARY_COLUMNS не пустые."""
    return all(
        not is_empty(sheet[f"{letter}{row}"].value) for letter in BOUNDARY_COLUMNS
    )


def _is_empty_row(sheet: Worksheet, row: int) -> bool:
    """Строка «пустая», если обе ячейки BOUNDARY_COLUMNS пустые.

    Строки за пределами sheet.max_row openpyxl возвращает как None,
    поэтому они также считаются пустыми.
    """
    return all(
        is_empty(sheet[f"{letter}{row}"].value) for letter in BOUNDARY_COLUMNS
    )


def _has_empty_gap(sheet: Worksheet, row: int) -> bool:
    """True, если BOUNDARY_GAP следующих строк (после row) пустые."""
    return all(_is_empty_row(sheet, row + offset) for offset in range(1, BOUNDARY_GAP + 1))


def determine_bounds(sheet: Worksheet) -> tuple[int, int] | None:
    """Определяет первую и последнюю строки таблицы (правило T1).

    Лист просматривается сверху вниз от HEADER_ROW + 1 с ранним выходом.

    Граница таблицы — первая строка, для которой одновременно:
    - ячейки A и E не пустые;
    - следующие BOUNDARY_GAP строк имеют пустые A и E.

    Если встретились BOUNDARY_GAP подряд пустых строк, а граница ещё не
    найдена, таблица закончилась (пустая таблица) — просмотр прекращается.

    Возвращает (первая, последняя) или None, если таблица пустая.
    """
    first_row = HEADER_ROW + 1
    row = first_row
    while row <= sheet.max_row:
        if _is_filled_row(sheet, row):
            if _has_empty_gap(sheet, row):
                return first_row, row
        elif _is_empty_row(sheet, row) and _has_empty_gap(sheet, row - 1):
            # BOUNDARY_GAP подряд пустых строк -> таблица закончилась.
            return None
        row += 1

    return None


def check_bounds(bounds: tuple[int, int] | None) -> list[Issue]:
    """Формирует ошибку T1, если таблица пустая."""
    if bounds is None:
        return [Issue("T1", "ОШИБКА СТРУКТУРЫ ТАБЛИЦЫ: Таблица пустая")]
    return []
