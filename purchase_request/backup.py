"""Резервное копирование заявки перед изменениями."""

import shutil
from datetime import datetime
from pathlib import Path


def timestamp() -> str:
    """Метка времени в формате yyyymmdd_hhmmss."""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def make_backup(path: Path, stamp: str | None = None) -> Path:
    """Создаёт копию заявки Имя_back_yyyymmdd_hhmmss.xlsx в папке заявки."""
    path = Path(path)
    stamp = stamp or timestamp()
    backup_path = path.with_name(f"{path.stem}_back_{stamp}{path.suffix}")
    shutil.copy2(path, backup_path)
    return backup_path
