"""Общие утилиты: нормализация строк и проверка ячеек на пустоту."""

import re

# Замена типографских символов на обычные (см. ТЗ, раздел «Общая часть»).
_TRANSLATE_TABLE = str.maketrans(
    {
        "–": "-",
        "—": "-",
        "‑": "-",
        "«": '"',
        "»": '"',
    }
)


def normalize(s: object) -> str:
    """Приводит строку к нижнему регистру и удаляет все пробельные символы.

    Используется для сравнения заголовков шапки с эталоном из COLUMNS.
    """
    s = str(s or "").replace("\xa0", " ").lower().replace("ё", "е")
    s = s.translate(_TRANSLATE_TABLE)
    return re.sub(r"\s+", "", s)


def is_empty(v: object) -> bool:
    """Проверка ячейки на пустоту по правилу из ТЗ."""
    return v is None or (isinstance(v, str) and not v.replace("\xa0", " ").strip())


def format_rows(rows: list[int]) -> str:
    """Форматирует список номеров строк как «5, 8, 12»."""
    return ", ".join(str(r) for r in sorted(rows))
