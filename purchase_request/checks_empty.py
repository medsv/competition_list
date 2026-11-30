"""Проверка пустых строк таблицы (правило E1, изменённое поведение)."""

from collections.abc import Collection

from openpyxl.worksheet.worksheet import Worksheet

from .config import COLUMN_LETTERS, HEADER_ROW
from .helpers import is_empty
from .models import Issue


def check_empty_rows(
    sheet: Worksheet, bounds: tuple[int, int], exclude_rows: Collection[int] = ()
) -> list[Issue]:
    """Правило E1: полностью пустые строки таблицы — ошибка «Пустая строка».

    Пустые строки больше не удаляются: для каждой строки, где все ячейки A–M
    пустые, формируется построчная ошибка, которая попадёт в столбец N.
    Строки из ``exclude_rows`` (затронутые объединёнными ячейками) пропускаются.
    """
    excluded = set(exclude_rows)
    first, last = bounds
    issues: list[Issue] = []
    for row in range(first, last + 1):
        if row in excluded:
            continue
        values = [sheet[f"{letter}{row}"].value for letter in COLUMN_LETTERS]
        if all(is_empty(value) for value in values):
            issues.append(Issue("E1", "Пустая строка", row=row))
    return issues
