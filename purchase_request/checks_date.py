"""Проверка даты поставки позиции (правила DATE_FMT, DATE_PAST)."""

from datetime import date, datetime

from openpyxl.worksheet.worksheet import Worksheet

from .classification import ClassifiedRow, RowKind
from .config import DATE_COL, DATE_FORMATS
from .helpers import is_empty
from .models import Issue, LEVEL_WARNING


def _parse_date(value: object) -> date | None:
    """Разбирает значение ячейки как дату.

    Принимает реальную дату Excel (datetime/date) и строку строго в одном из
    форматов ``DATE_FORMATS``. Возвращает None, если значение не является датой.
    """
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def check_dates(
    sheet: Worksheet, rows: list[ClassifiedRow], today: date | None = None
) -> list[Issue]:
    """Правила даты поставки (колонка L).

    - пустое значение допустимо (дата необязательна);
    - если значение не является датой — ошибка DATE_FMT;
    - если дата раньше текущей — предупреждение DATE_PAST.
    """
    current = today or date.today()
    issues: list[Issue] = []
    for item in rows:
        if item.kind != RowKind.POSITION:
            continue
        value = sheet[f"{DATE_COL}{item.row}"].value
        if is_empty(value):
            continue

        parsed = _parse_date(value)
        if parsed is None:
            issues.append(
                Issue(
                    "DATE_FMT",
                    "ОШИБКА ДАТЫ: В столбце L должна быть указана дата (дд.мм.гггг)",
                    row=item.row,
                )
            )
            continue
        if parsed < current:
            issues.append(
                Issue(
                    "DATE_PAST",
                    "ПРЕДУПРЕЖДЕНИЕ: Дата поставки раньше текущей даты",
                    row=item.row,
                    level=LEVEL_WARNING,
                )
            )
    return issues
