"""Общие модели профилей, таблиц, результатов и диагностики TableDiff."""

from collections.abc import Mapping
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from enum import StrEnum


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


type CellScalar = (
    str | int | float | Decimal | bool | date | datetime | time | timedelta
)


@dataclass(frozen=True)
class ExcelCellError:
    code: str


@dataclass(frozen=True)
class FormulaCell:
    cached: CellScalar | ExcelCellError | None
    expression: str | None = None


type RawCell = CellScalar | ExcelCellError | FormulaCell | None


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
