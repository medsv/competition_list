"""Проверка единиц измерения в позициях заявки."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .models import Issue, LEVEL_WARNING
from .units import STATUS_FIXED, STATUS_UNKNOWN, UnitsRegistry


def check_units(
    sheet: Worksheet, rows: list[ClassifiedRow], registry: UnitsRegistry
) -> list[Issue]:
    """Сверяет ед. изм. (колонка I) со справочником.

    - опечатка/синоним: значение I заменяется канонической формой, выдаётся
      предупреждение с номером строки (попадает в столбец N и лог);
    - неизвестная единица: только предупреждение, значение I не меняется.
    """
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        cell = sheet[f"I{item.row}"]
        result = registry.check(cell.value)
        if result.status == STATUS_FIXED:
            cell.value = result.canonical
            issues.append(
                Issue(
                    "UNIT_FIXED",
                    f"ПРЕДУПРЕЖДЕНИЕ: Ед. изм. «{result.raw}» исправлена на «{result.canonical}»",
                    row=item.row,
                    level=LEVEL_WARNING,
                )
            )
        elif result.status == STATUS_UNKNOWN:
            issues.append(
                Issue(
                    "UNIT_UNKNOWN",
                    f"ПРЕДУПРЕЖДЕНИЕ: Неизвестная ед. изм. «{result.raw}»",
                    row=item.row,
                    level=LEVEL_WARNING,
                )
            )
    return issues
