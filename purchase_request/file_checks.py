"""Проверки файла заявки (правила Fl1–Fl5)."""

from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.utils.exceptions import InvalidFileException

from .models import Issue, LEVEL_ERROR

# Магия OLE2/CFB: зашифрованный OOXML-файл упакован в этот контейнер.
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _lock_files(path: Path) -> list[Path]:
    """Возвращает lock-файлы офисных приложений рядом с заявкой."""
    candidates = [
        path.with_name(f"~${path.name}"),
        path.with_name(f".~lock.{path.name}#"),
    ]
    return [c for c in candidates if c.exists()]


def check_file(path: Path) -> tuple[list[Issue], Workbook | None]:
    """Выполняет проверки Fl1–Fl5.

    Возвращает список ошибок и открытую книгу (если файл пригоден к разбору).
    """
    issues: list[Issue] = []
    path = Path(path)

    # Fl1: формат файла — xlsx.
    if path.suffix.lower() != ".xlsx":
        issues.append(
            Issue(
                "Fl1",
                f"ОШИБКА ФАЙЛА: Формат файла должен быть xlsx, получен «{path.suffix or 'без расширения'}»",
            )
        )
        return issues, None

    if not path.is_file():
        issues.append(Issue("Fl1", f"ОШИБКА ФАЙЛА: Файл не найден: {path}"))
        return issues, None

    # Fl2: файл не должен быть открыт другим пользователем.
    locks = _lock_files(path)
    if locks:
        names = ", ".join(lock.name for lock in locks)
        issues.append(
            Issue(
                "Fl2",
                f"ОШИБКА ФАЙЛА: Файл открыт другим пользователем (найдены lock-файлы: {names}). "
                "Закройте файл и повторите проверку",
            )
        )
        return issues, None

    # Fl3: файл не должен быть защищён паролем.
    try:
        with path.open("rb") as handle:
            head = handle.read(len(_OLE2_MAGIC))
    except OSError as exc:
        issues.append(Issue("Fl3", f"ОШИБКА ФАЙЛА: Не удалось прочитать файл: {exc}"))
        return issues, None
    if head == _OLE2_MAGIC:
        issues.append(
            Issue("Fl3", "ОШИБКА ФАЙЛА: Файл защищён паролем. Снимите защиту и повторите проверку")
        )
        return issues, None

    try:
        workbook = openpyxl.load_workbook(path)
    except InvalidFileException as exc:
        issues.append(Issue("Fl3", f"ОШИБКА ФАЙЛА: Файл повреждён или защищён паролем: {exc}"))
        return issues, None
    except Exception as exc:  # noqa: BLE001 - любая ошибка чтения трактуется как повреждение
        issues.append(Issue("Fl3", f"ОШИБКА ФАЙЛА: Не удалось открыть файл: {exc}"))
        return issues, None

    # Fl4: должна быть только одна вкладка (лист).
    if len(workbook.sheetnames) != 1:
        issues.append(
            Issue(
                "Fl4",
                "ОШИБКА ФАЙЛА: В книге должна быть ровно одна вкладка, "
                f"найдено: {len(workbook.sheetnames)} ({', '.join(workbook.sheetnames)})",
            )
        )

    # Fl5: лист не должен быть защищён от записи.
    sheet = workbook.active
    if sheet.protection.sheet:
        issues.append(
            Issue("Fl5", "ОШИБКА ФАЙЛА: Лист защищён от записи. Снимите защиту листа")
        )

    if any(issue.level == LEVEL_ERROR for issue in issues):
        return issues, workbook
    return issues, workbook
