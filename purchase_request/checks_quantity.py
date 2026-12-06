"""Проверка количества позиции (правила QTY_NUM, QTY_POS, QTY_INT, QTY_FMT)."""

import math

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import QTY_COL
from .helpers import is_empty
from .models import Issue, LEVEL_WARNING
from .units import UnitsRegistry

_UNIT_COL = "I"

# Минимум значащих цифр для значений меньше 1.
_SIG_DIGITS = 3
# Минимальное число знаков после запятой для значений меньше 1.
_MIN_DECIMALS = 2
# Ограничение сверху на число знаков после запятой (защита от длинных хвостов).
_MAX_DECIMALS = 10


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


def _decimals_for_float(number: float) -> int:
    """Число знаков после запятой для float-единицы измерения.

    - для значений >= 1 всегда 2 знака;
    - для значений < 1 обеспечивается не менее 3 значащих цифр, затем
      отбрасываются хвостовые нули, но не менее 2 знаков после запятой
      (0,011 → 3 знака; 0,5 → 2 знака; 0,25 → 2 знака);
    - если 3 значащие цифры округляются до 1 и более (например, 0,9999),
      применяется правило для значений >= 1 (2 знака).
    """
    if number >= 1:
        return 2

    exp = math.floor(math.log10(number))
    decimals = _SIG_DIGITS - 1 - exp
    if round(number, decimals) >= 1:
        return 2

    # Отбрасываем хвостовые нули: уменьшаем число знаков, пока значение
    # от этого не меняется, но не менее 2 знаков после запятой.
    while decimals > _MIN_DECIMALS and round(number, decimals) == round(
        number, decimals - 1
    ):
        decimals -= 1

    return max(_MIN_DECIMALS, min(decimals, _MAX_DECIMALS))


def _format_string(decimals: int) -> str:
    """Строка формата Excel для заданного числа знаков после запятой."""
    if decimals <= 0:
        return "0"
    return "0." + "0" * decimals


def _normalize_format(number_format: str | None) -> str:
    """Нормализует строку формата для сравнения.

    Пустой формат и «General» приводятся к единому виду; запятая как
    десятичный разделитель заменяется точкой (в файле формат хранится с точкой).
    """
    if not number_format:
        return "General"
    return number_format.strip().replace(",", ".")


def _format_issue(row: int, decimals: int) -> Issue:
    """Формирует предупреждение об изменении формата количества."""
    return Issue(
        "QTY_FMT",
        f"ПРЕДУПРЕЖДЕНИЕ: Формат количества изменён ({decimals} символов после запятой)",
        row=row,
        level=LEVEL_WARNING,
    )


def check_quantities(
    sheet: Worksheet, rows: list[ClassifiedRow], registry: UnitsRegistry
) -> list[Issue]:
    """Проверяет колонку J «Кол-во».

    - QTY_NUM: значение должно быть числом;
    - QTY_POS: значение должно быть больше нуля (проверяется для всех позиций
      независимо от типа единицы измерения, включая неизвестные);
    - QTY_INT: для единиц измерения с типом int значение должно быть целым
      (дробное значение — ошибка);
    - QTY_FMT: формат ячейки приводится к ожидаемому в зависимости от типа
      единицы измерения. Для int — 0 знаков после запятой (применяется только
      если пройдена проверка QTY_INT). Для float — 2 знака для значений >= 1
      и не менее 3 значащих цифр (без хвостовых нулей) для значений < 1.
      Для неизвестных единиц формат не изменяется.
    """
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        cell = sheet[f"{QTY_COL}{item.row}"]
        value = cell.value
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

        if number <= 0:
            issues.append(
                Issue(
                    "QTY_POS",
                    "ОШИБКА КОЛИЧЕСТВА: Должно быть больше нуля",
                    row=item.row,
                )
            )
            continue

        expected = registry.expected_type(sheet[f"{_UNIT_COL}{item.row}"].value)

        if expected == "int":
            if not number.is_integer():
                issues.append(
                    Issue(
                        "QTY_INT",
                        "ОШИБКА КОЛИЧЕСТВА: Должно быть целое число",
                        row=item.row,
                    )
                )
                # Формат не трогаем, пока не пройдена проверка QTY_INT.
                continue
            decimals = 0
        elif expected == "float":
            decimals = _decimals_for_float(number)
        else:
            # Неизвестная единица измерения — формат не нормализуется.
            continue

        desired = _format_string(decimals)
        if _normalize_format(cell.number_format) != desired:
            cell.number_format = desired
            issues.append(_format_issue(item.row, decimals))

    return issues
