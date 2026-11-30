"""Проверка кода оборудования позиции (правило CODE_FMT)."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import CODE_COL
from .helpers import is_empty
from .models import Issue


def check_codes(sheet: Worksheet, rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило CODE_FMT: код оборудования должен быть одним словом."""
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        value = sheet[f"{CODE_COL}{item.row}"].value
        if is_empty(value):
            continue
        if len(str(value).split()) > 1:
            issues.append(
                Issue(
                    "CODE_FMT",
                    "ОШИБКА КОДА: Код оборудования должен быть одним словом",
                    row=item.row,
                )
            )
    return issues
