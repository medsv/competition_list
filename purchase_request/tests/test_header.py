"""Тесты проверки Заголовка (правило H1)."""

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from purchase_request.checks_header import check_headers
from purchase_request.classification import ClassifiedRow, RowKind

FIRST = 5


def make_sheet(rows: dict[int, dict[str, object]]) -> Worksheet:
    ws = Workbook().active
    assert isinstance(ws, Worksheet)
    for row, cells in rows.items():
        for letter, value in cells.items():
            ws[f"{letter}{row}"] = value  # type: ignore[assignment]
    return ws


def test_header_with_e_and_k_is_valid() -> None:
    sheet = make_sheet({FIRST: {"E": "Группа", "K": "примечание"}})
    rows = [ClassifiedRow(FIRST, RowKind.HEADER)]

    assert check_headers(sheet, rows) == []


def test_header_with_e_only_is_valid() -> None:
    sheet = make_sheet({FIRST: {"E": "Группа"}})
    rows = [ClassifiedRow(FIRST, RowKind.HEADER)]

    assert check_headers(sheet, rows) == []


def test_header_with_extra_column_reports_h1() -> None:
    # Заполнена колонка B — недопустимо в Заголовке.
    sheet = make_sheet({FIRST: {"E": "Группа", "B": "этап"}})
    rows = [ClassifiedRow(FIRST, RowKind.HEADER)]

    issues = check_headers(sheet, rows)

    assert [issue.code for issue in issues] == ["H1"]
    assert issues[0].row == FIRST


def test_non_header_rows_ignored() -> None:
    sheet = make_sheet({FIRST: {"E": "Группа", "B": "этап"}})
    rows = [ClassifiedRow(FIRST, RowKind.POSITION)]

    assert check_headers(sheet, rows) == []
