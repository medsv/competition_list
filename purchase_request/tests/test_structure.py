"""Тесты определения границ таблицы (правило T1, determine_bounds)."""

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from purchase_request import structure
from purchase_request.config import HEADER_ROW
from purchase_request.structure import determine_bounds

FIRST = HEADER_ROW + 1  # 5


def make_sheet(rows: dict[int, tuple[str | None, str | None]]) -> Worksheet:
    """Создаёт лист в памяти и проставляет значения в колонки A и E.

    ``rows`` — словарь {номер строки: (значение A, значение E)}.
    Значение None означает пустую ячейку.
    """
    ws = Workbook().active
    assert isinstance(ws, Worksheet)
    for row, (a_value, e_value) in rows.items():
        if a_value is not None:
            ws[f"A{row}"] = a_value
        if e_value is not None:
            ws[f"E{row}"] = e_value
    return ws


@pytest.mark.parametrize(
    "rows, expected",
    [
        # Пустая таблица: сразу после шапки три пустые строки.
        ({}, None),
        # Одна строка данных, далее за пределами листа — пусто.
        ({5: ("id", "name")}, (FIRST, 5)),
        # Две заполненные строки подряд.
        ({5: ("id1", "n1"), 6: ("id2", "n2")}, (FIRST, 6)),
        # Разрыв в одну пустую строку не завершает таблицу.
        ({5: ("id1", "n1"), 7: ("id2", "n2")}, (FIRST, 7)),
        # Разрыв в две пустые строки не завершает таблицу.
        ({5: ("id1", "n1"), 8: ("id2", "n2")}, (FIRST, 8)),
        # Блок из трёх пустых строк (6–8) завершает таблицу на строке 5.
        ({5: ("id1", "n1"), 9: ("id2", "n2")}, (FIRST, 5)),
        # Частично заполненная строка (только A) — не кандидат.
        ({5: ("id1", None)}, None),
        # Частично заполненная строка (только E) — не кандидат.
        ({5: (None, "n1")}, None),
        # Три пустые строки сразу после шапки, данные ниже — пустая таблица.
        ({8: ("id", "name")}, None),
    ],
)
def test_determine_bounds(
    rows: dict[int, tuple[str | None, str | None]],
    expected: tuple[int, int] | None,
) -> None:
    assert determine_bounds(make_sheet(rows)) == expected


def test_determine_bounds_uses_configurable_gap(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Правило использует настраиваемый BOUNDARY_GAP (а не жёсткие 3)."""
    monkeypatch.setattr(structure, "BOUNDARY_GAP", 2)

    # При разрыве в две пустые строки (6, 7) таблица уже завершается.
    assert determine_bounds(make_sheet({5: ("id1", "n1"), 8: ("id2", "n2")})) == (
        FIRST,
        5,
    )
    # При разрыве в одну строку (6) таблица продолжается до строки 7.
    assert determine_bounds(make_sheet({5: ("id1", "n1"), 7: ("id2", "n2")})) == (
        FIRST,
        7,
    )
