"""Настройка лог-файла и консольного вывода."""

import logging
from pathlib import Path

from .backup import timestamp

LOGGER_NAME = "purchase_request"
_FORMAT = "%(asctime)s [%(levelname)s] %(message)s"


def log_file_path(application_path: Path, log_dir: Path | None, stamp: str) -> Path:
    """Путь к лог-файлу Имя_файла_заявки_yyyymmdd_hhmmss.log."""
    application_path = Path(application_path)
    directory = Path(log_dir) if log_dir else application_path.parent
    return directory / f"{application_path.stem}_{stamp}.log"


def setup_logging(application_path: Path, log_dir: Path | None = None) -> tuple[logging.Logger, Path]:
    """Создаёт логгер с выводом в консоль и в лог-файл."""
    stamp = timestamp()
    path = log_file_path(application_path, log_dir, stamp)
    path.parent.mkdir(parents=True, exist_ok=True)

    logger = logging.getLogger(LOGGER_NAME)
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    logger.propagate = False

    formatter = logging.Formatter(_FORMAT)

    console = logging.StreamHandler()
    console.setFormatter(formatter)
    logger.addHandler(console)

    file_handler = logging.FileHandler(path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    return logger, path


def shutdown_logging() -> None:
    """Закрывает файловые обработчики логгера."""
    logger = logging.getLogger(LOGGER_NAME)
    for handler in list(logger.handlers):
        handler.close()
        logger.removeHandler(handler)
