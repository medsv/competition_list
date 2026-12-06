"""Тесты проверки количества позиции (правила QTY_NUM, QTY_POS, QTY_INT, QTY_FMT)."""

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from purchase_request.checks_quantity import check_quantities
from purchase_request.classification import ClassifiedRow, RowKind
from purchase_request.units import UnitsRegistry

FIRST = 5


def make_sheet(rows: dict[int, tuple[object, object]]) -> Worksheet:
    """Создаёт лист в памяти и проставляет значения I (ед. изм.) и J (кол-во).

    ``rows`` — словарь {номер строки: (значение I, значение J)}.
    """
    ws = Workbook().active
    assert isinstance(ws, Worksheet)
    for row, (unit, qty) in rows.items():
        ws[f"I{row}"] = unit  # type: ignore[assignment]
        ws[f"J{row}"] = qty  # type: ignore[assignment]
    return ws


@pytest.fixture(scope="module")
def registry() -> UnitsRegistry:
    return UnitsRegistry()


def _codes(issues) -> list[str]:
    return [issue.code for issue in issues]


@pytest.mark.parametrize(
    "unit, qty, expected",
    [
        # Корректные значения (формат General → QTY_FMT).
        ("шт", 5, ["QTY_FMT"]),
        ("шт", 1.0, ["QTY_FMT"]),          # целое вида 1.0 допустимо
        ("м", 2.5, ["QTY_FMT"]),           # float-единица допускает дробь
        ("м", "1,5", ["QTY_FMT"]),         # запятая как десятичный разделитель
        ("шт", "10", ["QTY_FMT"]),
        # Не число.
        ("шт", "abc", ["QTY_NUM"]),
        ("шт", None, []),                  # пусто пропускается (P1 контролирует заполнение)
        ("шт", "  ", []),
        # Не больше нуля.
        ("шт", 0, ["QTY_POS"]),
        ("м", 0, ["QTY_POS"]),
        ("шт", -3, ["QTY_POS"]),
        ("м", "-0,5", ["QTY_POS"]),
        # Неизвестная единица: QTY_POS проверяется, QTY_INT/QTY_FMT — нет.
        ("неведомая", 0, ["QTY_POS"]),
        ("неведомая", -1, ["QTY_POS"]),
        ("неведомая", 2.5, []),
        # Дробное для int-единицы: формат не трогается.
        ("шт", 1.5, ["QTY_INT"]),
        ("шт", "1,5", ["QTY_INT"]),
        # Дробное для неизвестной единицы не проверяется.
        ("неведомая", 1.5, []),
    ],
)
def test_check_quantities(
    registry: UnitsRegistry,
    unit: object,
    qty: object,
    expected: list[str],
) -> None:
    sheet = make_sheet({FIRST: (unit, qty)})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issues = check_quantities(sheet, rows, registry)

    assert _codes(issues) == expected


def test_ignores_non_position_rows(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("шт", 0), FIRST + 1: ("шт", 0)})
    rows = [
        ClassifiedRow(FIRST, RowKind.HEADER),
        ClassifiedRow(FIRST + 1, RowKind.OTHER),
    ]

    assert check_quantities(sheet, rows, registry) == []


def test_qty_num_message(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("шт", "abc")})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issue = check_quantities(sheet, rows, registry)[0]

    assert issue.code == "QTY_NUM"
    assert issue.message == "ОШИБКА КОЛИЧЕСТВА: Должно быть число"
    assert issue.row == FIRST


def test_qty_pos_message(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("шт", 0)})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issue = check_quantities(sheet, rows, registry)[0]

    assert issue.code == "QTY_POS"
    assert issue.message == "ОШИБКА КОЛИЧЕСТВА: Должно быть больше нуля"
    assert issue.row == FIRST


def test_qty_int_message(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("шт", 1.5)})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issue = check_quantities(sheet, rows, registry)[0]

    assert issue.code == "QTY_INT"
    assert issue.message == "ОШИБКА КОЛИЧЕСТВА: Должно быть целое число"
    assert issue.row == FIRST


# --- Проверка формата количества (QTY_FMT) ---


@pytest.mark.parametrize(
    "unit, qty, expected_decimals",
    [
        # float >= 1: всегда 2 знака.
        ("м", 2.5, 2),
        ("м", 12, 2),
        ("м", 1.0, 2),
        ("кг", 100.5, 2),
        # float < 1: не менее 3 значащих цифр без хвостовых нулей,
        # но не менее 2 знаков после запятой.
        ("м", 0.011, 3),      # 0,011 → 3 знака
        ("м", 0.5, 2),        # 0,5   → 2 знака (минимум)
        ("м", 0.25, 2),       # 0,25  → 2 знака
        ("м", 0.1234, 3),     # 0,123 → 3 знака
        ("м", 0.12, 2),       # 0,12  → 2 знака
        ("м", 0.9999, 2),     # округление до 1 → правило для >= 1
        # int: 0 знаков.
        ("шт", 5, 0),
        ("шт", 1.0, 0),
    ],
)
def test_qty_fmt_decimals(
    registry: UnitsRegistry, unit: str, qty: float, expected_decimals: int
) -> None:
    sheet = make_sheet({FIRST: (unit, qty)})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issues = check_quantities(sheet, rows, registry)

    cell = sheet[f"J{FIRST}"]
    expected_format = "0" if expected_decimals == 0 else "0." + "0" * expected_decimals
    assert cell.number_format == expected_format
    assert _codes(issues) == ["QTY_FMT"]
    assert issues[0].message == (
        f"ПРЕДУПРЕЖДЕНИЕ: Формат количества изменён "
        f"({expected_decimals} символов после запятой)"
    )
    assert issues[0].row == FIRST


def test_qty_fmt_no_warning_when_format_matches(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("шт", 5)})
    sheet[f"J{FIRST}"].number_format = "0"
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    assert check_quantities(sheet, rows, registry) == []


def test_qty_fmt_comma_separator_is_normalized(registry: UnitsRegistry) -> None:
    # Формат с запятой как разделителем эквивалентен формату с точкой.
    sheet = make_sheet({FIRST: ("м", 2.5)})
    sheet[f"J{FIRST}"].number_format = "0,00"
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    assert check_quantities(sheet, rows, registry) == []


def test_qty_fmt_not_touched_for_unknown_unit(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("неведомая", 0.011)})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    assert check_quantities(sheet, rows, registry) == []
    assert sheet[f"J{FIRST}"].number_format == "General"


def test_qty_fmt_not_touched_when_qty_int_fails(registry: UnitsRegistry) -> None:
    sheet = make_sheet({FIRST: ("шт", 1.5)})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issues = check_quantities(sheet, rows, registry)

    assert _codes(issues) == ["QTY_INT"]
    assert sheet[f"J{FIRST}"].number_format == "General"
