"""Классификация строк таблицы заявки (правила R1–R4)."""

from dataclasses import dataclass
from enum import Enum

from openpyxl.worksheet.worksheet import Worksheet

from .config import COLUMN_LETTERS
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


def _is_fully_empty(sheet: Worksheet, row: int) -> bool:
    """True, если все ячейки A–M строки пустые (признак правила E1)."""
    return all(is_empty(sheet[f"{letter}{row}"].value) for letter in COLUMN_LETTERS)


def classify_rows(sheet: Worksheet, bounds: tuple[int, int]) -> list[ClassifiedRow]:
    """Классифицирует строки таблицы по правилам R1–R3.

    R1: ячейка E не пустая, I и J пустые -> Заголовок.
    R2: ячейка E не пустая, I или J не пустые -> Позиция.
    R3: иначе -> Прочее.
    """
    first, last = bounds
    result: list[ClassifiedRow] = []
    for row in range(first, last + 1):
        e_empty = is_empty(sheet[f"E{row}"].value)
        i_empty = is_empty(sheet[f"I{row}"].value)
        j_empty = is_empty(sheet[f"J{row}"].value)
        if not e_empty and i_empty and j_empty:
            # R1: E заполнена, I и J пустые -> Заголовок.
            result.append(ClassifiedRow(row, RowKind.HEADER))
        elif not e_empty:
            # R2: E заполнена, I или J не пустые -> Позиция.
            result.append(ClassifiedRow(row, RowKind.POSITION))
        else:
            # R3: иначе -> Прочее.
            result.append(ClassifiedRow(row, RowKind.OTHER))
    return result


def check_other_rows(sheet: Worksheet, rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило R3: строка «Прочее» — ошибка типа 2 (с привязкой к строке).

    Полностью пустые строки исключаются: за них отвечает правило E1.
    """
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.OTHER:
            continue
        if _is_fully_empty(sheet, item.row):
            continue
        issues.append(
            Issue(
                "R3",
                "ОШИБКА ФОРМАТА СТРОКИ: Не является ни заголовком, ни позицией",
                row=item.row,
            )
        )
    return issues


def check_positions_exist(rows: list[ClassifiedRow]) -> list[Issue]:
    """Правило R4: в таблице должна быть хотя бы одна Позиция (тип 1)."""
    if any(item.kind == RowKind.POSITION for item in rows):
        return []
    return [Issue("R4", "ОШИБКА СОДЕРЖАНИЯ ТАБЛИЦЫ: Таблица не содержит позиций")]
