"""Общие модели профилей, таблиц, результатов и диагностики TableDiff."""

import re
from collections.abc import Mapping
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation, localcontext
from enum import StrEnum
from pathlib import Path
from typing import Literal


class FieldRole(StrEnum):
    KEY = "key"
    COMPARE = "compare"
    INFO = "info"


class FieldType(StrEnum):
    TEXT = "text"
    NUMBER = "number"
    DATE = "date"


class DiagnosticSeverity(StrEnum):
    ERROR = "error"
    WARNING = "warning"


class DataSource(StrEnum):
    OLD = "old"
    NEW = "new"


class DiagnosticCode(StrEnum):
    DUPLICATE_PROPERTY = "duplicate_property"
    INVALID_PROFILE = "invalid_profile"
    INVALID_VALUE_TYPE = "invalid_value_type"
    EMPTY_KEY = "empty_key"
    DUPLICATE_KEY = "duplicate_key"
    EMPTY_SOURCE = "empty_source"
    PROFILE_READ_ERROR = "profile_read_error"
    PROFILE_EXISTS = "profile_exists"
    PROFILE_WRITE_ERROR = "profile_write_error"
    PROFILE_REPLACE_REFUSED = "profile_replace_refused"
    PROFILE_TARGET_CHANGED = "profile_target_changed"
    PROFILE_CLEANUP_WARNING = "profile_cleanup_warning"
    INVALID_TABLE_STRUCTURE = "invalid_table_structure"
    FORMULA_CACHED_VALUE = "formula_cached_value"
    FORMULA_CACHE_MISSING = "formula_cache_missing"
    EXCEL_CELL_ERROR = "excel_cell_error"
    EMPTY_NEW_NOT_ALLOWED = "empty_new_not_allowed"
    NUMERIC_CALCULATION_ERROR = "numeric_calculation_error"
    WORKBOOK_READ_ERROR = "workbook_read_error"
    UNSUPPORTED_WORKBOOK_FORMAT = "unsupported_workbook_format"
    INVALID_WORKBOOK = "invalid_workbook"
    MISSING_SHEET = "missing_sheet"
    UNSUPPORTED_SHEET_TYPE = "unsupported_sheet_type"
    MISSING_COLUMN = "missing_column"
    AMBIGUOUS_COLUMN = "ambiguous_column"
    WORKBOOK_CHANGED_DURING_READ = "workbook_changed_during_read"
    UNSUPPORTED_FORMULA_TYPE = "unsupported_formula_type"
    INVALID_TABLE_RANGE = "invalid_table_range"
    REPORT_WRITE_ERROR = "report_write_error"
    REPORT_LIMIT_EXCEEDED = "report_limit_exceeded"
    REPORT_EXISTS = "report_exists"
    REPORT_REPLACE_REFUSED = "report_replace_refused"
    REPORT_TARGET_CHANGED = "report_target_changed"
    REPORT_CLEANUP_WARNING = "report_cleanup_warning"


@dataclass(frozen=True)
class TableConfig:
    sheet: str
    header_row: int
    last_row: int | None = None


@dataclass(frozen=True)
class FieldConfig:
    id: str
    label: str
    old_column: str
    new_column: str
    role: FieldRole
    type: FieldType
    percent: bool = False


@dataclass(frozen=True)
class ProfileConfig:
    version: int
    old: TableConfig
    new: TableConfig
    fields: tuple[FieldConfig, ...]


@dataclass(frozen=True)
class ExcelDateValue:
    raw_value: str
    representation: Literal["serial", "iso"]
    date_system: Literal["1900", "1904"] | None
    calendar_date: date | None
    has_nonzero_time: bool
    has_timezone: bool = False

    def __post_init__(self) -> None:
        if self.calendar_date is not None and type(self.calendar_date) is not date:
            raise TypeError("calendar_date должна содержать date или None")
        if type(self.has_nonzero_time) is not bool or type(self.has_timezone) is not bool:
            raise TypeError("Признаки времени и зоны должны быть bool")
        expected = excel_date_parts(self.raw_value, self.representation, self.date_system)
        if expected != (self.calendar_date, self.has_nonzero_time, self.has_timezone):
            raise ValueError("Производные поля не соответствуют исходной дате")


def excel_date_parts(
    raw: str, representation: str, system: str | None
) -> tuple[date | None, bool, bool]:
    if representation == "serial":
        if system not in ("1900", "1904") or not re.fullmatch(
            r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?", raw
        ):
            raise ValueError("Недопустимый серийный литерал или эпоха")
        with localcontext() as context:
            context.traps[InvalidOperation] = True
            try:
                value = Decimal(raw)
            except InvalidOperation as exc:
                raise ValueError("Серийный литерал превышает возможности Decimal") from exc
        digits = value.as_tuple()
        exponent = int(digits.exponent)
        fractional = exponent < 0 and any(digits.digits[exponent:])
        maximum = 2958465 if system == "1900" else 2957003
        if value < 0 or value >= maximum + 1:
            return None, fractional, False
        day = int(value)
        if system == "1900" and day in (0, 60):
            return None, fractional, False
        epoch = date(1904, 1, 1) if system == "1904" else date(1899, 12, 31)
        offset = day - int(system == "1900" and day > 60)
        return epoch + timedelta(days=offset), fractional, False
    if representation != "iso" or system is not None:
        raise ValueError("Недопустимое представление ISO или эпоха")
    match = re.fullmatch(
        r"(?P<day>[0-9]{4}-[0-9]{2}-[0-9]{2})(?:T(?P<clock>[0-9]{2}:[0-9]{2}:[0-9]{2})"
        r"(?:\.(?P<fraction>[0-9]+))?(?P<zone>Z|[+-](?:[01][0-9]|2[0-3]):[0-5][0-9])?)?", raw
    )
    if match is None:
        raise ValueError("Недопустимая ISO-дата")
    clock = time.fromisoformat(match["clock"]) if match["clock"] else time.min
    nonzero = clock != time.min or bool((match["fraction"] or "").strip("0"))
    return date.fromisoformat(match["day"]), nonzero, match["zone"] is not None


type CellScalar = (
    str | int | float | Decimal | bool | date | datetime | time | timedelta
    | ExcelDateValue
)


@dataclass(frozen=True)
class ExcelCellError:
    code: str


@dataclass(frozen=True)
class FormulaCell:
    cached: CellScalar | ExcelCellError | None
    expression: str | None = None


type RawCell = CellScalar | ExcelCellError | FormulaCell | None


def has_row_content(cells: Mapping[str, RawCell]) -> bool:
    return any(value is not None for value in cells.values())


@dataclass(frozen=True)
class RawRow:
    number: int
    cells: Mapping[str, RawCell]


@dataclass(frozen=True)
class RawTable:
    source: DataSource
    sheet: str
    columns: Mapping[str, int]
    rows: tuple[RawRow, ...]
    path: str | None = None


type KeyPart = str | Decimal | date
type Key = tuple[KeyPart, ...]
type NormalizedValue = KeyPart | None


@dataclass(frozen=True)
class InvalidInfo:
    raw: RawCell
    reason: DiagnosticCode


@dataclass(frozen=True)
class Diagnostic:
    severity: DiagnosticSeverity
    code: DiagnosticCode
    message: str
    source: DataSource | None = None
    path: str | None = None
    sheet: str | None = None
    row: int | None = None
    column: int | None = None
    cell_address: str | None = None
    field_id: str | None = None
    profile_parameter: str | None = None
    normalized_key: Key | None = None
    conflicting_rows: tuple[int, ...] = ()
    invalid_info: InvalidInfo | None = None
    conflicting_columns: tuple[int, ...] = ()


@dataclass(frozen=True)
class ProfileLoadResult:
    profile: ProfileConfig | None
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def success(self) -> bool:
        return self.profile is not None


@dataclass(frozen=True)
class NormalizedRecord:
    key: Key
    row: int
    values: Mapping[str, NormalizedValue | InvalidInfo]


@dataclass(frozen=True)
class FieldChange:
    field_id: str
    before: NormalizedValue
    after: NormalizedValue
    delta: Decimal | None = None
    percent: Decimal | None = None


@dataclass(frozen=True)
class ChangedRecord:
    key: Key
    old_row: int
    new_row: int
    changes: tuple[FieldChange, ...]
    info: Mapping[str, NormalizedValue | InvalidInfo]


@dataclass(frozen=True)
class ComparisonSummary:
    old_rows: int
    new_rows: int
    added: int
    removed: int
    changed: int
    unchanged: int
    field_changes: int


@dataclass(frozen=True)
class ComparisonData:
    summary: ComparisonSummary
    added: tuple[NormalizedRecord, ...]
    removed: tuple[NormalizedRecord, ...]
    changed: tuple[ChangedRecord, ...]
    unchanged_keys: tuple[Key, ...]


@dataclass(frozen=True)
class ComparisonResult:
    data: ComparisonData | None
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def success(self) -> bool:
        return self.data is not None


@dataclass(frozen=True)
class TableReadResult:
    table: RawTable | None
    diagnostics: tuple[Diagnostic, ...] = ()


@dataclass(frozen=True)
class ReportContext:
    old_path: Path
    new_path: Path
    profile_path: Path | None = None
