"""Тесты классификации строк (правила R1–R4)."""

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from purchase_request.classification import (
    RowKind,
    check_other_rows,
    check_positions_exist,
    classify_rows,
)

FIRST = 5


def make_sheet(rows: dict[int, dict[str, object]]) -> Worksheet:
    """Создаёт лист и проставляет значения по колонкам.

    ``rows`` — словарь {номер строки: {буква колонки: значение}}.
    """
    ws = Workbook().active
    assert isinstance(ws, Worksheet)
    for row, cells in rows.items():
        for letter, value in cells.items():
            ws[f"{letter}{row}"] = value  # type: ignore[assignment]
    return ws


def test_header_when_e_filled_and_ij_empty() -> None:
    sheet = make_sheet({FIRST: {"E": "Группа", "K": "примечание"}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert rows[0].kind == RowKind.HEADER


def test_position_when_e_filled_and_i_filled() -> None:
    sheet = make_sheet({FIRST: {"E": "Наименование", "I": "шт"}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert rows[0].kind == RowKind.POSITION


def test_position_when_e_filled_and_j_filled() -> None:
    sheet = make_sheet({FIRST: {"E": "Наименование", "J": 5}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert rows[0].kind == RowKind.POSITION


def test_other_when_e_empty() -> None:
    # E пустая, но строка не пустая (заполнена G) -> Прочее.
    sheet = make_sheet({FIRST: {"G": "ABC"}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert rows[0].kind == RowKind.OTHER


def test_other_when_row_fully_empty() -> None:
    sheet = make_sheet({FIRST: {}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert rows[0].kind == RowKind.OTHER


def test_check_other_rows_reports_non_empty_other() -> None:
    sheet = make_sheet({FIRST: {"G": "ABC"}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    issues = check_other_rows(sheet, rows)

    assert [issue.code for issue in issues] == ["R3"]
    assert issues[0].row == FIRST
    assert issues[0].message == (
        "ОШИБКА ФОРМАТА СТРОКИ: Не является ни заголовком, ни позицией"
    )


def test_check_other_rows_skips_fully_empty() -> None:
    sheet = make_sheet({FIRST: {}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert check_other_rows(sheet, rows) == []


def test_check_positions_exist_passes_when_position_present() -> None:
    sheet = make_sheet({FIRST: {"E": "Наименование", "I": "шт"}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    assert check_positions_exist(rows) == []


def test_check_positions_exist_reports_r4_without_positions() -> None:
    sheet = make_sheet({FIRST: {"E": "Группа"}})
    rows = classify_rows(sheet, (FIRST, FIRST))

    issues = check_positions_exist(rows)

    assert [issue.code for issue in issues] == ["R4"]
    assert issues[0].row is None
    assert issues[0].message == (
        "ОШИБКА СОДЕРЖАНИЯ ТАБЛИЦЫ: Таблица не содержит позиций"
    )
