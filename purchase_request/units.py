"""
Справочник единиц измерения и их проверка в заявке. 
Сокращения единиц измерения взяты из 
Общероссийский классификатор единиц измерения (ОКЕИ) ОК 015-94 (МК 002-97)
"""

import csv
from dataclasses import dataclass
from pathlib import Path

from .config import UNITS_CSV_PATH
from .helpers import normalize

STATUS_OK = "ok"
STATUS_FIXED = "fixed"
STATUS_UNKNOWN = "unknown"


@dataclass
class UnitCheckResult:
    """Результат проверки значения единицы измерения."""

    status: str
    canonical: str | None
    raw: str


class UnitsRegistry:
    """Справочник единиц измерения из CSV (код; каноническая форма; синонимы; тип)."""

    def __init__(self, path: Path | str = UNITS_CSV_PATH) -> None:
        self._path = Path(path)
        # нормализованное написание -> каноническая форма
        self._lookup: dict[str, str] = {}
        # каноническая форма -> ожидаемый тип данных (int/float)
        self._types: dict[str, str] = {}
        self._load()

    def _load(self) -> None:
        with self._path.open(encoding="utf-8-sig", newline="") as handle:
            reader = csv.DictReader(handle, delimiter=";")
            for row in reader:
                canonical = (row.get("Каноническая форма") or "").strip()
                if not canonical:
                    continue
                data_type = (row.get("Тип данных") or "").strip().lower()
                if data_type in {"int", "float"}:
                    self._types[normalize(canonical)] = data_type
                self._lookup.setdefault(normalize(canonical), canonical)
                synonyms = row.get("Допустимые синонимы") or ""
                for synonym in synonyms.split(","):
                    synonym = synonym.strip()
                    if synonym:
                        self._lookup.setdefault(normalize(synonym), canonical)

    def check(self, value: object) -> UnitCheckResult:
        """Сверяет значение со справочником.

        - status == ok: написание совпадает с канонической формой;
        - status == fixed: найден синоним, требуется замена на каноническую форму;
        - status == unknown: значение отсутствует в справочнике.
        """
        raw = "" if value is None else str(value).strip()
        if not raw:
            return UnitCheckResult(STATUS_UNKNOWN, None, raw)

        key = normalize(raw)
        canonical = self._lookup.get(key)
        if canonical is None:
            return UnitCheckResult(STATUS_UNKNOWN, None, raw)
        if normalize(canonical) == key:
            return UnitCheckResult(STATUS_OK, canonical, raw)
        return UnitCheckResult(STATUS_FIXED, canonical, raw)

    def expected_type(self, value: object) -> str | None:
        """Возвращает ожидаемый тип данных (int/float) для единицы измерения.

        Для неизвестных единиц измерения возвращает None — тогда тип «Кол-во»
        не проверяется.
        """
        raw = "" if value is None else str(value).strip()
        if not raw:
            return None
        canonical = self._lookup.get(normalize(raw))
        if canonical is None:
            return None
        return self._types.get(normalize(canonical))
