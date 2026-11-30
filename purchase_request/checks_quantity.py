"""Проверка количества позиции (правила QTY_NUM, QTY_INT)."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import QTY_COL
from .helpers import is_empty
from .models import Issue
from .units import UnitsRegistry

_UNIT_COL = "I"


def _to_number(value: object) -> float | None:
    """Преобразует значение ячейки в число или возвращает None."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("\xa0", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def check_quantities(
    sheet: Worksheet, rows: list[ClassifiedRow], registry: UnitsRegistry
) -> list[Issue]:
    """Проверяет колонку J «Кол-во».

    - QTY_NUM: значение должно быть числом;
    - QTY_INT: для единиц измерения с типом int значение должно быть целым
      (дробное значение — ошибка).
    """
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        value = sheet[f"{QTY_COL}{item.row}"].value
        if is_empty(value):
            continue

        number = _to_number(value)
        if number is None:
            issues.append(
                Issue(
                    "QTY_NUM",
                    "ОШИБКА КОЛИЧЕСТВА: Должно быть число",
                    row=item.row,
                )
            )
            continue

        expected = registry.expected_type(sheet[f"{_UNIT_COL}{item.row}"].value)
        if expected == "int" and not number.is_integer():
            issues.append(
                Issue(
                    "QTY_INT",
                    "ОШИБКА КОЛИЧЕСТВА: Должно быть целое число",
                    row=item.row,
                )
            )
    return issues
