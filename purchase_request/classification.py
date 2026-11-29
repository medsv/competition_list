"""Классификация строк таблицы заявки (правила R1–R3)."""

from dataclasses import dataclass
from enum import Enum

from openpyxl.worksheet.worksheet import Worksheet

from .helpers import is_empty
from .models import Issue

KIND_HEADER = "header"
KIND_POSITION = "position"
KIND_OTHER = "other"


class RowKind(str, Enum):
    HEADER = KIND_HEADER
    POSITION = KIND_POSITION
    OTHER = KIND_OTHER


@dataclass
class ClassifiedRow:
    row: int
    kind: RowKind


def classify_rows(sheet: Worksheet, bounds: tuple[int, int]) -> list[ClassifiedRow]:
    """Классифицирует строки таблицы по правилам R1 и R2."""
    first, last = bounds
    result: list[ClassifiedRow] = []
    for row in range(first, last + 1):
        i_empty = is_empty(sheet[f"I{row}"].value)
        j_empty = is_empty(sheet[f"J{row}"].value)
        if i_empty and j_empty:
            # R1: I и J пустые -> Заголовок.
            result.append(ClassifiedRow(row, RowKind.HEADER))
        elif not is_empty(sheet[f"G{row}"].value) or not is_empty(
            sheet[f"H{row}"].value
        ):
            # R2: заполнена одна из ячеек G, H -> Позиция.
            result.append(ClassifiedRow(row, RowKind.POSITION))
        else:
            result.append(ClassifiedRow(row, RowKind.OTHER))
    return result


def check_positions_exist(rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило R3: в таблице должна быть хотя бы одна Позиция."""
    if any(item.kind == RowKind.POSITION for item in rows):
        return []
    return [Issue("R3", "ОШИБКА СОДЕРЖАНИЯ ТАБЛИЦЫ: Таблица не содержит позиций")]
