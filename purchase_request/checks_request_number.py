"""Проверка номера заявки «ЗЗ в 1Ф» (правила REQ_NUM, REQ_NUM_DIFF)."""

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import REQUEST_NUMBER_COL
from .helpers import is_empty
from .models import Issue


def check_request_numbers(
    sheet: Worksheet, rows: list[ClassifiedRow]
) -> list[Issue]:
    """Правила для колонки M «ЗЗ в 1Ф».

    - REQ_NUM: номер должен состоять только из цифр;
    - REQ_NUM_DIFF: номер должен быть одинаковым во всех строках. Эталон —
      номер с максимальным количеством упоминаний среди заполненных строк
      позиций (при равной частоте — номер с самым ранним первым вхождением
      сверху вниз). Ошибка выдаётся только для строк, значение которых
      отличается от эталона.
    """
    issues: list[Issue] = []
    filled: list[tuple[int, str]] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        value = sheet[f"{REQUEST_NUMBER_COL}{item.row}"].value
        if is_empty(value):
            continue
        text = str(value).strip()
        filled.append((item.row, text))

    if not filled:
        return issues

    for row, text in filled:
        if not text.isdigit():
            issues.append(
                Issue(
                    "REQ_NUM",
                    "ОШИБКА НОМЕРА ЗАЯВКИ: Номер заявки должен состоять только из цифр",
                    row=row,
                )
            )

    counts: dict[str, int] = {}
    first_seen: dict[str, int] = {}
    for index, (_, text) in enumerate(filled):
        counts[text] = counts.get(text, 0) + 1
        first_seen.setdefault(text, index)

    reference = max(counts, key=lambda value: (counts[value], -first_seen[value]))

    for row, text in filled:
        if text != reference:
            issues.append(
                Issue(
                    "REQ_NUM_DIFF",
                    "ОШИБКА НОМЕРА ЗАЯВКИ: Номер заявки должен быть одинаковым "
                    "во всех строках",
                    row=row,
                )
            )
    return issues
