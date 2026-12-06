"""Тесты проверки Позиции (правило P1)."""

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from purchase_request.checks_position import check_positions
from purchase_request.classification import ClassifiedRow, RowKind
from purchase_request.config import POSITION_REQUIRED_COLUMNS

FIRST = 5


def make_sheet(rows: dict[int, dict[str, object]]) -> Worksheet:
    ws = Workbook().active
    assert isinstance(ws, Worksheet)
    for row, cells in rows.items():
        for letter, value in cells.items():
            ws[f"{letter}{row}"] = value  # type: ignore[assignment]
    return ws


def _full_position() -> dict[str, object]:
    return {letter: "x" for letter in POSITION_REQUIRED_COLUMNS}


def test_full_position_is_valid() -> None:
    sheet = make_sheet({FIRST: _full_position()})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    assert check_positions(sheet, rows) == []


def test_missing_e_reports_p1() -> None:
    cells = _full_position()
    del cells["E"]
    sheet = make_sheet({FIRST: cells})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    issues = check_positions(sheet, rows)

    assert [issue.code for issue in issues] == ["P1"]
    assert issues[0].row == FIRST
    assert "Наименование" in issues[0].message


def test_non_position_rows_ignored() -> None:
    sheet = make_sheet({FIRST: {}})
    rows = [ClassifiedRow(FIRST, RowKind.HEADER)]

    assert check_positions(sheet, rows) == []
