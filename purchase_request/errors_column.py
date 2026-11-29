"""Работа со столбцом N «Ошибки»."""

from copy import copy

from openpyxl.worksheet.worksheet import Worksheet

from .config import ERRORS_COL, ERRORS_HEADER, HEADER_ROW
from .helpers import is_empty
from .models import Issue

SOURCE_COL = "K"


def has_content(sheet: Worksheet, last_row: int) -> bool:
    """Проверка ER1: есть ли непустые ячейки в N от шапки до последней строки."""
    for row in range(HEADER_ROW, last_row + 1):
        if not is_empty(sheet[f"{ERRORS_COL}{row}"].value):
            return True
    return False


def clear(sheet: Worksheet, last_row: int) -> None:
    """Очищает содержимое столбца N от шапки до последней строки."""
    for row in range(HEADER_ROW, last_row + 1):
        sheet[f"{ERRORS_COL}{row}"].value = None


def _copy_style(source, target) -> None:
    if source.has_style:
        target._style = copy(source._style)


def _ensure_column(sheet: Worksheet) -> None:
    """Создаёт столбец N по образцу столбца K (ширина и формат ячеек)."""
    source_width = sheet.column_dimensions[SOURCE_COL].width
    if source_width is not None:
        sheet.column_dimensions[ERRORS_COL].width = source_width


def write(sheet: Worksheet, grouped: dict[int, list[Issue]], last_row: int) -> None:
    """Заполняет столбец N сообщениями об ошибках типа 2."""
    if not grouped:
        return

    _ensure_column(sheet)

    header_cell = sheet[f"{ERRORS_COL}{HEADER_ROW}"]
    header_cell.value = ERRORS_HEADER
    _copy_style(sheet[f"{SOURCE_COL}{HEADER_ROW}"], header_cell)

    for row, issues in grouped.items():
        if row < HEADER_ROW or row > last_row:
            continue
        cell = sheet[f"{ERRORS_COL}{row}"]
        cell.value = "\n".join(issue.message for issue in issues)
        _copy_style(sheet[f"{SOURCE_COL}{row}"], cell)
