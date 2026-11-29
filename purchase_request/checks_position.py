"""Проверки Позиции на корректность (правило P1)."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import COLUMNS, POSITION_REQUIRED_COLUMNS
from .helpers import is_empty
from .models import Issue


def check_positions(sheet: Worksheet, rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило P1: обязательные поля позиции не должны быть пустыми."""
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        missing = [
            letter
            for letter in POSITION_REQUIRED_COLUMNS
            if is_empty(sheet[f"{letter}{item.row}"].value)
        ]
        if not missing:
            continue
        names = ", ".join(COLUMNS[letter]["short_name"] for letter in missing)
        issues.append(
            Issue(
                "P1",
                f"ОШИБКА ФОРМАТА ПОЗИЦИИ: {names} - обязательное поле для позиции",
                row=item.row,
            )
        )
    return issues
