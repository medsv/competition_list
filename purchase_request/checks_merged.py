"""Проверка объединённых ячеек в таблице заявки."""

from openpyxl.worksheet.worksheet import Worksheet

from .models import Issue


def merged_rows(sheet: Worksheet, bounds: tuple[int, int]) -> set[int]:
    """Возвращает номера строк таблицы, затронутых объединёнными ячейками."""
    first, last = bounds
    affected: set[int] = set()
    for merged_range in sheet.merged_cells.ranges:
        top = max(merged_range.min_row, first)
        bottom = min(merged_range.max_row, last)
        for row in range(top, bottom + 1):
            affected.add(row)
    return affected


def check_merged_cells(sheet: Worksheet, bounds: tuple[int, int]) -> list[Issue]:
    """Запрещает объединённые ячейки в строках таблицы.

    Заголовки групп в реальных заявках часто смёржены A:M, из-за чего строка
    ошибочно распознаётся как Заголовок или пустая. Для каждой затронутой
    строки таблицы формируется отдельная ошибка.
    """
    return [
        Issue(
            "MERGED",
            "ОШИБКА ФОРМАТА ТАБЛИЦЫ: Объединённые ячейки в таблице не допускаются",
            row=row,
        )
        for row in sorted(merged_rows(sheet, bounds))
    ]
