"""Проверка формата ID позиции (правило ID_FMT)."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import ID_COL, ID_PATTERN
from .helpers import is_empty
from .models import Issue


def check_ids(sheet: Worksheet, rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило ID_FMT: ID должен соответствовать шаблону.

    Пробелы в начале и в конце значения удаляются (результат записывается
    обратно в ячейку), затем строка сверяется с ``ID_PATTERN``. Пустые ID
    пропускаются — за них отвечает правило P1.
    """
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        cell = sheet[f"{ID_COL}{item.row}"]
        value = cell.value
        if is_empty(value):
            continue

        text = str(value).strip()
        if text != str(value):
            cell.value = text

        if not ID_PATTERN.fullmatch(text):
            issues.append(
                Issue(
                    "ID_FMT",
                    "ОШИБКА ID: Некорректный формат ID",
                    row=item.row,
                )
            )
    return issues
