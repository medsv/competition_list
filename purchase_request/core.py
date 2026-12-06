"""Оркестрация полного сценария проверки заявки."""

import logging
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from . import backup, errors_column
from .checks_code import check_codes
from .checks_date import check_dates
from .checks_empty import check_empty_rows
from .checks_header import check_headers
from .checks_id import check_ids
from .checks_merged import check_merged_cells, merged_rows
from .checks_position import check_positions
from .checks_quantity import check_quantities
from .checks_request_number import check_request_numbers
from .checks_unique import check_duplicate_positions, check_unique_ids
from .checks_units import check_units
from .classification import classify_rows, check_other_rows, check_positions_exist
from .config import HEADER_ROW, UNITS_CSV_PATH
from .file_checks import check_file
from .format_checks import check_format
from .models import CheckReport, Issue, LEVEL_ERROR, LEVEL_WARNING
from .structure import check_bounds, determine_bounds
from .units import UnitsRegistry


@dataclass
class VerificationResult:
    """Результат проверки заявки."""

    report: CheckReport = field(default_factory=CheckReport)
    backup_path: Path | None = None
    output_path: Path | None = None
    saved: bool = False

    @property
    def success(self) -> bool:
        return not self.report.has_errors


def _log_issues(logger: logging.Logger, report: CheckReport) -> None:
    for issue in report.issues:
        text = issue.as_console_text()
        if issue.level == LEVEL_ERROR:
            logger.error(text)
        elif issue.level == LEVEL_WARNING:
            logger.warning(text)
        else:
            logger.info(text)


def _print_report(logger: logging.Logger, report: CheckReport) -> None:
    if not report.issues:
        logger.info("Проверка завершена: ошибок не найдено")
        return
    logger.info("Итог проверки: ошибок — %d, предупреждений — %d",
                sum(1 for i in report.issues if i.level == LEVEL_ERROR),
                sum(1 for i in report.issues if i.level == LEVEL_WARNING))


def _save(workbook: Workbook, source: Path, out_dir: Path | str | None) -> Path:
    target_dir = Path(out_dir) if out_dir else source.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / source.name
    workbook.save(target)
    return target


def verify(
    application_path: Path | str,
    logger: logging.Logger,
    out_dir: Path | str | None = None,
    units_path: Path | str = UNITS_CSV_PATH,
) -> VerificationResult:
    """Выполняет проверку заявки по ТЗ (п.1).

    Порядок: Fl → F → (объединения) → T1 → E1 (пустые строки) → R
    → H/P/ID/Код/Дата/ЗЗ в 1Ф → UID/дубликаты → единицы → Кол-во
    → столбец N → сохранение.
    """
    source = Path(application_path)
    result = VerificationResult()
    report = result.report

    logger.info("Проверка заявки: %s", source)

    # Проверки файла Fl1–Fl5.
    file_issues, workbook = check_file(source)
    report.extend(file_issues)
    if report.has_errors:
        _log_issues(logger, report)
        _print_report(logger, report)
        return result

    assert workbook is not None
    sheet = workbook.active
    assert isinstance(sheet, Worksheet)

    # Проверки шапки F1–F3.
    report.extend(check_format(sheet))
    if report.has_errors:
        _log_issues(logger, report)
        _print_report(logger, report)
        return result

    # Резервная копия создаётся перед любыми изменениями файла.
    result.backup_path = backup.make_backup(source)
    logger.info("Создана резервная копия: %s", result.backup_path.name)

    original_last_row = sheet.max_row

    # Предупреждение ER1: столбец N будет перезаписан.
    if errors_column.has_content(sheet, original_last_row):
        report.add(
            Issue("ER1", "ПРЕДУПРЕЖДЕНИЕ: Столбец N будет перезаписан", level=LEVEL_WARNING)
        )

    # Объединённые ячейки проверяем до определения границ (сохраняем исходные номера).
    merged_bounds = (HEADER_ROW + 1, original_last_row)
    merged = merged_rows(sheet, merged_bounds)
    report.extend(check_merged_cells(sheet, merged_bounds))
    if report.has_errors:
        _log_issues(logger, report)
        _print_report(logger, report)
        return result

    # Границы таблицы (T1) определяем до проверки пустых строк.
    bounds = determine_bounds(sheet)
    report.extend(check_bounds(bounds))
    if report.has_errors:
        _log_issues(logger, report)
        _print_report(logger, report)
        return result

    assert bounds is not None
    last_row = bounds[1]

    # Пустые строки (E1): не удаляем, а помечаем ошибкой «Пустая строка».
    # Строки с объединёнными ячейками не считаем пустыми.
    empty_issues = check_empty_rows(sheet, bounds, exclude_rows=merged)

    # Классификация строк (R1–R3) и правило R4.
    rows = classify_rows(sheet, bounds)
    r3_issues = check_other_rows(sheet, rows)
    r4_issues = check_positions_exist(rows)

    # Ошибки пустых строк и строк «Прочее» не останавливают проверку — они
    # попадут в столбец N.
    report.extend(empty_issues)
    report.extend(r3_issues)

    # R4 (нет позиций) — критическая ошибка. Перед остановкой ошибки типа 2
    # (E1, R3) записываются в столбец N, и файл сохраняется.
    if r4_issues:
        report.extend(r4_issues)
        errors_column.clear(sheet, last_row)
        grouped = report.rows_issues()
        if grouped:
            errors_column.write(sheet, grouped, last_row)
        result.output_path = _save(workbook, source, out_dir)
        result.saved = True
        logger.info("Результат сохранён: %s", result.output_path)
        _log_issues(logger, report)
        _print_report(logger, report)
        return result

    # Построчные проверки.
    report.extend(check_headers(sheet, rows))
    report.extend(check_positions(sheet, rows))
    report.extend(check_ids(sheet, rows))
    report.extend(check_codes(sheet, rows))
    report.extend(check_dates(sheet, rows))
    report.extend(check_request_numbers(sheet, rows))
    report.extend(check_unique_ids(sheet, rows))
    report.extend(check_duplicate_positions(sheet, rows))

    registry = UnitsRegistry(units_path)
    report.extend(check_units(sheet, rows, registry))
    report.extend(check_quantities(sheet, rows, registry))

    # Столбец N: очистка и запись ошибок типа 2.
    errors_column.clear(sheet, last_row)
    grouped = report.rows_issues()
    if grouped:
        errors_column.write(sheet, grouped, last_row)

    result.output_path = _save(workbook, source, out_dir)
    result.saved = True
    logger.info("Результат сохранён: %s", result.output_path)

    _log_issues(logger, report)
    _print_report(logger, report)
    return result
