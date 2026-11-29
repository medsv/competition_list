"""Проверки уникальности: ID и связки полей позиции."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import COLUMNS, DUPLICATE_KEY_COLUMNS
from .helpers import format_rows, is_empty, normalize
from .models import Issue


def _position_rows(rows: list[ClassifiedRow]) -> list[int]:
    return [item.row for item in rows if item.kind == RowKind.POSITION]


def check_unique_ids(sheet: Worksheet, rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило UID: значения ID должны быть уникальны."""
    seen: dict[str, list[int]] = {}
    for row in _position_rows(rows):
        value = sheet[f"A{row}"].value
        if is_empty(value):
            continue
        key = normalize(value)
        seen.setdefault(key, []).append(row)

    issues: list[Issue] = []
    for row_numbers in seen.values():
        if len(row_numbers) < 2:
            continue
        numbers = format_rows(row_numbers)
        for row in row_numbers:
            issues.append(
                Issue(
                    "UID",
                    f"ОШИБКА ID: Повторяющиеся значения ID (строки {numbers})",
                    row=row,
                )
            )
    return issues


def check_duplicate_positions(
    sheet: Worksheet, rows: list[ClassifiedRow]
) -> list[Issue]:
    """Дубликаты позиции: одинаковые связки B+C+D+E+F+G+H."""
    seen: dict[tuple[str, ...], list[int]] = {}
    for row in _position_rows(rows):
        key = tuple(
            normalize(sheet[f"{letter}{row}"].value) for letter in DUPLICATE_KEY_COLUMNS
        )
        if not any(key):
            continue
        seen.setdefault(key, []).append(row)

    issues: list[Issue] = []
    for row_numbers in seen.values():
        if len(row_numbers) < 2:
            continue
        numbers = format_rows(row_numbers)
        fields = "+".join(COLUMNS[letter]["short_name"] for letter in DUPLICATE_KEY_COLUMNS)
        for row in row_numbers:
            issues.append(
                Issue(
                    "DUP",
                    f"ОШИБКА ДУБЛИРОВАНИЯ: Позиция повторяется (строки {numbers}), "
                    f"связка {fields}",
                    row=row,
                )
            )
    return issues
