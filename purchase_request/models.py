"""Модели результатов проверки."""

from dataclasses import dataclass, field

LEVEL_ERROR = "ОШИБКА"
LEVEL_WARNING = "ПРЕДУПРЕЖДЕНИЕ"


@dataclass
class Issue:
    """Одно сообщение проверки.

    ``row`` задан только для ошибок типа 2 (с привязкой к номеру строки),
    которые дублируются в столбец N. Ошибки типа 1 имеют ``row is None``.
    """

    code: str
    message: str
    row: int | None = None
    level: str = LEVEL_ERROR

    @property
    def is_row_level(self) -> bool:
        return self.row is not None

    def as_console_text(self) -> str:
        if self.row is not None:
            return f"Строка {self.row}: {self.message}"
        return self.message


@dataclass
class CheckReport:
    """Итог проверки заявки."""

    issues: list[Issue] = field(default_factory=list)

    def add(self, issue: Issue) -> None:
        self.issues.append(issue)

    def extend(self, issues: list[Issue]) -> None:
        self.issues.extend(issues)

    @property
    def type1(self) -> list[Issue]:
        return [i for i in self.issues if i.row is None]

    @property
    def type2(self) -> list[Issue]:
        return [i for i in self.issues if i.row is not None]

    @property
    def has_errors(self) -> bool:
        return any(i.level == LEVEL_ERROR for i in self.issues)

    def rows_issues(self) -> dict[int, list[Issue]]:
        """Группирует ошибки типа 2 по номеру строки."""
        grouped: dict[int, list[Issue]] = {}
        for issue in self.type2:
            assert issue.row is not None
            grouped.setdefault(issue.row, []).append(issue)
        return grouped
