"""Проверки Заголовка на корректность (правило H1)."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import COLUMNS, COLUMN_LETTERS, HEADER_ALLOWED_COLUMNS
from .helpers import is_empty
from .models import Issue


def check_headers(sheet: Worksheet, rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило H1: в Заголовке допустимо заполнение только полей E и K."""
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.HEADER:
            continue
        extra = [
            letter
            for letter in COLUMN_LETTERS
            if letter not in HEADER_ALLOWED_COLUMNS
            and not is_empty(sheet[f"{letter}{item.row}"].value)
        ]
        if extra:
            allowed = ", ".join(
                COLUMNS[letter]["short_name"] for letter in sorted(HEADER_ALLOWED_COLUMNS)
            )
            filled = ", ".join(COLUMNS[letter]["short_name"] for letter in extra)
            issues.append(
                Issue(
                    "H1",
                    f"ОШИБКА ФОРМАТА ЗАГОЛОВКА: В Заголовке могут быть заполнены только "
                    f"поля {allowed}, заполнены: {filled}",
                    row=item.row,
                )
            )
    return issues
