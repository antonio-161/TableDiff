"""Проверка таблиц, индексация и расчёты TableDiff в памяти."""

from collections.abc import Iterator, Mapping
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import (
    ROUND_HALF_EVEN,
    Clamped,
    Context,
    Decimal,
    DivisionByZero,
    FloatOperation,
    InvalidOperation,
    Overflow,
    Underflow,
)
from types import MappingProxyType

from models import (
    CellScalar,
    ChangedRecord,
    ComparisonData,
    ComparisonResult,
    ComparisonSummary,
    DataSource,
    Diagnostic,
    DiagnosticCode,
    DiagnosticSeverity,
    ExcelCellError,
    ExcelDateValue,
    has_row_content,
    FieldChange,
    FieldConfig,
    FieldRole,
    FieldType,
    FormulaCell,
    InvalidInfo,
    Key,
    KeyPart,
    NormalizedRecord,
    NormalizedValue,
    ProfileConfig,
    RawRow,
    RawTable,
    TableConfig,
)


_EXPECTED_VALUE = {
    FieldType.TEXT: "Ожидается текст.",
    FieldType.NUMBER: "Ожидается конечное число.",
    FieldType.DATE: "Ожидается дата или дата со временем ровно в полночь.",
}


@dataclass(frozen=True)
class _TableIndex:
    """Индекс и диагностика одного источника после проверки."""

    records: Mapping[Key, NormalizedRecord] | None
    # При ошибке структуры число строк с содержимым не определялось.
    non_empty_rows: int | None
    diagnostics: tuple[Diagnostic, ...]


def compare_tables(
    profile: ProfileConfig,
    old: RawTable,
    new: RawTable,
    *,
    allow_empty_new: bool = False,
) -> ComparisonResult:
    """Сверить две таблицы в памяти по проверенному профилю."""
    if type(allow_empty_new) is not bool:
        raise TypeError("Для allow_empty_new требуется логическое значение.")

    context = _new_numeric_context()
    old_index = _build_table_index(profile, old, DataSource.OLD)
    new_index = _build_table_index(profile, new, DataSource.NEW)
    diagnostics = [*old_index.diagnostics, *new_index.diagnostics]
    for table, index in ((old, old_index), (new, new_index)):
        diagnostics.extend(
            _empty_source_diagnostics(
                table, index.non_empty_rows, allow_empty_new
            )
        )
    if any(d.severity is DiagnosticSeverity.ERROR for d in diagnostics):
        return ComparisonResult(None, tuple(diagnostics))

    old_records = old_index.records
    new_records = new_index.records
    if old_records is None or new_records is None:
        raise RuntimeError("Индекс сверки отсутствует без блокирующей ошибки.")

    compare_fields = tuple(
        field for field in profile.fields if field.role is FieldRole.COMPARE
    )
    info_fields = tuple(
        field.id for field in profile.fields if field.role is FieldRole.INFO
    )
    added: list[NormalizedRecord] = []
    changed: list[ChangedRecord] = []
    unchanged: list[Key] = []
    for key, new_record in new_records.items():
        old_record = old_records.get(key)
        if old_record is None:
            added.append(new_record)
            continue
        changes, field_errors = _compare_record_fields(
            compare_fields, old_record, new_record, new, context
        )
        if field_errors:
            diagnostics.extend(field_errors)
        elif changes:
            info = {
                field_id: new_record.values[field_id]
                for field_id in info_fields
            }
            changed.append(
                ChangedRecord(
                    key,
                    old_record.row,
                    new_record.row,
                    tuple(changes),
                    MappingProxyType(info),
                )
            )
        else:
            unchanged.append(key)

    if any(d.severity is DiagnosticSeverity.ERROR for d in diagnostics):
        return ComparisonResult(None, tuple(diagnostics))

    removed = tuple(
        record for key, record in old_records.items() if key not in new_records
    )
    summary = ComparisonSummary(
        old_rows=len(old_records),
        new_rows=len(new_records),
        added=len(added),
        removed=len(removed),
        changed=len(changed),
        unchanged=len(unchanged),
        field_changes=sum(len(record.changes) for record in changed),
    )
    data = ComparisonData(
        summary, tuple(added), removed, tuple(changed), tuple(unchanged)
    )
    return ComparisonResult(data, tuple(diagnostics))


def _empty_source_diagnostics(
    table: RawTable, non_empty_rows: int | None, allow_empty_new: bool
) -> Iterator[Diagnostic]:
    if non_empty_rows != 0:
        return
    yield Diagnostic(
        DiagnosticSeverity.WARNING,
        DiagnosticCode.EMPTY_SOURCE,
        "Источник не содержит записей.",
        source=table.source,
        path=table.path,
        sheet=table.sheet,
    )
    if table.source is DataSource.NEW and not allow_empty_new:
        yield Diagnostic(
            DiagnosticSeverity.ERROR,
            DiagnosticCode.EMPTY_NEW_NOT_ALLOWED,
            "Для сверки с пустой новой таблицей требуется явное разрешение.",
            source=table.source,
            path=table.path,
            sheet=table.sheet,
        )


def _compare_record_fields(
    fields: tuple[FieldConfig, ...],
    old_record: NormalizedRecord,
    new_record: NormalizedRecord,
    new_table: RawTable,
    context: Context,
) -> tuple[list[FieldChange], list[Diagnostic]]:
    changes: list[FieldChange] = []
    errors: list[Diagnostic] = []
    for field in fields:
        before = old_record.values[field.id]
        after = new_record.values[field.id]
        if isinstance(before, InvalidInfo) or isinstance(after, InvalidInfo):
            raise RuntimeError("В индексе ошибочное значение поля сравнения.")
        if before == after:
            continue

        delta: Decimal | None = None
        percent: Decimal | None = None
        if field.type is FieldType.NUMBER:
            calculation = _calculate_numeric_change(
                context,
                field,
                before,
                after,
                key=new_record.key,
                new_table=new_table,
                new_row=new_record.row,
            )
            if isinstance(calculation, Diagnostic):
                errors.append(calculation)
                continue
            delta, percent = calculation
        changes.append(FieldChange(field.id, before, after, delta, percent))
    return changes, errors


def _build_table_index(
    profile: ProfileConfig, table: RawTable, expected_source: DataSource
) -> _TableIndex:
    """Обработать один источник с проверенным профилем."""
    diagnostics = list(
        _validate_table_structure(profile, table, expected_source)
    )
    if diagnostics:
        return _TableIndex(None, None, tuple(diagnostics))

    records: dict[Key, NormalizedRecord] = {}
    rows_by_key: dict[Key, list[int]] = {}
    non_empty_rows = 0
    for row in table.rows:
        if not has_row_content(row.cells):
            continue
        non_empty_rows += 1

        key, record, row_diagnostics = _normalize_row(
            table, row, profile.fields
        )
        diagnostics.extend(row_diagnostics)
        if key is None:
            continue
        numbers = rows_by_key.setdefault(key, [])
        if not numbers and record is not None:
            records[key] = record
        numbers.append(row.number)

    for key, numbers in rows_by_key.items():
        if len(numbers) > 1:
            diagnostics.append(
                Diagnostic(
                    DiagnosticSeverity.ERROR,
                    DiagnosticCode.DUPLICATE_KEY,
                    "Ключ встречается в нескольких строках.",
                    source=table.source,
                    path=table.path,
                    sheet=table.sheet,
                    normalized_key=key,
                    conflicting_rows=tuple(sorted(numbers)),
                )
            )

    if any(d.severity is DiagnosticSeverity.ERROR for d in diagnostics):
        return _TableIndex(None, non_empty_rows, tuple(diagnostics))
    return _TableIndex(
        MappingProxyType(records), non_empty_rows, tuple(diagnostics)
    )


def _validate_table_structure(
    profile: ProfileConfig, table: RawTable, expected_source: DataSource
) -> Iterator[Diagnostic]:
    settings = (
        profile.old if expected_source is DataSource.OLD else profile.new
    )
    if table.source is not expected_source:
        source = table.source
        source_name = (
            source.value if isinstance(source, DataSource) else source
        )
        yield _structure_error(
            table,
            f"Ожидается источник {expected_source.value!r}, "
            f"передан {source_name!r}.",
        )
    if table.sheet != settings.sheet:
        yield _structure_error(table, f"Ожидается лист {settings.sheet!r}.")

    field_ids = {field.id for field in profile.fields}
    if isinstance(table.columns, Mapping):
        yield from _field_id_diagnostics(
            table, set(table.columns), field_ids, "в сопоставлении столбцов"
        )
        for field_id, column in table.columns.items():
            if type(column) is not int or column < 1:
                yield _structure_error(
                    table,
                    f"Некорректный номер столбца {column!r} для {field_id!r}.",
                    field_id=field_id,
                )
    else:
        yield _structure_error(table, "Ожидается сопоставление столбцов.")

    yield from _validate_rows(table, settings, field_ids)


def _validate_rows(
    table: RawTable, settings: TableConfig, field_ids: set[str]
) -> Iterator[Diagnostic]:
    if not isinstance(table.rows, tuple):
        yield _structure_error(table, "Ожидается кортеж строк.")
        return

    seen: set[int] = set()
    last = settings.last_row
    for position, row in enumerate(table.rows, start=1):
        if not isinstance(row, RawRow):
            yield _structure_error(table, f"Некорректная строка №{position}.")
            continue

        number = row.number
        row_number = None
        if type(number) is not int or number < 1:
            yield _structure_error(
                table, f"Некорректный номер строки {number!r}."
            )
        else:
            row_number = number
            if (
                number <= settings.header_row
                or (last is not None and number > last)
            ):
                yield _structure_error(
                    table, "Строка за пределами диапазона данных.", row=number
                )
            if number in seen:
                yield _structure_error(
                    table, "Номер строки повторяется.", row=number
                )
            seen.add(number)

        if isinstance(row.cells, Mapping):
            yield from _field_id_diagnostics(
                table,
                set(row.cells),
                field_ids,
                "в ячейках строки",
                row=row_number,
            )
        else:
            yield _structure_error(
                table, "Ожидается сопоставление ячеек.", row=row_number
            )


def _field_id_diagnostics(
    table: RawTable,
    actual: set[str],
    expected: set[str],
    location: str,
    *,
    row: int | None = None,
) -> Iterator[Diagnostic]:
    differences = (
        (expected - actual, "Отсутствует поле"),
        (actual - expected, "Лишнее поле"),
    )
    for field_ids, reason in differences:
        for field_id in sorted(field_ids, key=repr):
            column = None
            if isinstance(table.columns, Mapping):
                number = table.columns.get(field_id)
                if type(number) is int and number > 0:
                    column = number
            yield _structure_error(
                table,
                f"{reason} {field_id!r} {location}.",
                row=row,
                column=column,
                field_id=field_id,
            )


def _structure_error(
    table: RawTable,
    message: str,
    *,
    row: int | None = None,
    column: int | None = None,
    field_id: str | None = None,
) -> Diagnostic:
    return Diagnostic(
        DiagnosticSeverity.ERROR,
        DiagnosticCode.INVALID_TABLE_STRUCTURE,
        message,
        source=table.source if isinstance(table.source, DataSource) else None,
        path=table.path,
        sheet=table.sheet if isinstance(table.sheet, str) else None,
        row=row,
        column=column,
        cell_address=(
            _cell_address(row, column)
            if row is not None and column is not None
            else None
        ),
        field_id=field_id if isinstance(field_id, str) else None,
    )


def _normalize_row(
    table: RawTable, row: RawRow, fields: tuple[FieldConfig, ...]
) -> tuple[Key | None, NormalizedRecord | None, tuple[Diagnostic, ...]]:
    key_parts: list[KeyPart] = []
    values: dict[str, NormalizedValue | InvalidInfo] = {}
    diagnostics: list[Diagnostic] = []
    has_error = False
    has_key_error = False

    for field in fields:
        value, cell_diagnostics = _normalize_cell(table, row, field)
        diagnostics.extend(cell_diagnostics)
        if any(
            diagnostic.severity is DiagnosticSeverity.ERROR
            for diagnostic in cell_diagnostics
        ):
            has_error = True
            if field.role is FieldRole.KEY:
                has_key_error = True
            continue
        values[field.id] = value
        if field.role is FieldRole.KEY:
            if value is None or isinstance(value, InvalidInfo):
                raise RuntimeError("Компонент ключа отсутствует без ошибки.")
            key_parts.append(value)

    key = None if has_key_error else tuple(key_parts)
    record = None
    if key is not None and not has_error:
        record = NormalizedRecord(key, row.number, MappingProxyType(values))
    return key, record, tuple(diagnostics)


def _normalize_cell(
    table: RawTable, row: RawRow, field: FieldConfig
) -> tuple[NormalizedValue | InvalidInfo, tuple[Diagnostic, ...]]:
    """Нормализовать ячейку из сопоставленной с профилем строки."""
    raw = row.cells[field.id]
    value = raw.cached if isinstance(raw, FormulaCell) else raw
    diagnostics: list[Diagnostic] = []

    if isinstance(value, ExcelCellError):
        code = DiagnosticCode.EXCEL_CELL_ERROR
        message = f"Ошибка Excel {value.code}."
    elif isinstance(raw, FormulaCell) and value is None:
        code = DiagnosticCode.FORMULA_CACHE_MISSING
        message = "У формулы отсутствует сохранённый результат."
    else:
        if isinstance(raw, FormulaCell):
            diagnostics.append(
                _cell_diagnostic(
                    table,
                    row,
                    field,
                    DiagnosticSeverity.WARNING,
                    DiagnosticCode.FORMULA_CACHED_VALUE,
                    "Использован сохранённый результат формулы. "
                    "Он может быть неактуален.",
                )
            )

        normalized, reason = _normalize_scalar(value, field)
        if reason is None:
            return normalized, tuple(diagnostics)
        code = reason
        message = (
            "Компонент ключа не заполнен."
            if code is DiagnosticCode.EMPTY_KEY
            else _EXPECTED_VALUE[field.type]
        )

    invalid_info = None
    severity = DiagnosticSeverity.ERROR
    if field.role is FieldRole.INFO:
        invalid_info = InvalidInfo(raw, code)
        severity = DiagnosticSeverity.WARNING
    diagnostics.append(
        _cell_diagnostic(
            table,
            row,
            field,
            severity,
            code,
            message,
            invalid_info=invalid_info,
        )
    )
    return invalid_info, tuple(diagnostics)


def _normalize_scalar(
    value: CellScalar | None, field: FieldConfig
) -> tuple[NormalizedValue, DiagnosticCode | None]:
    is_key = field.role is FieldRole.KEY
    if value is None:
        return None, DiagnosticCode.EMPTY_KEY if is_key else None

    if field.type is FieldType.TEXT:
        if isinstance(value, str):
            text = value.strip() if is_key else value
            if is_key and not text:
                return None, DiagnosticCode.EMPTY_KEY
            return text, None
    elif field.type is FieldType.NUMBER:
        number = _decimal_value(value)
        if number is not None and number.is_finite():
            return number, None
    elif field.type is FieldType.DATE:
        if isinstance(value, ExcelDateValue):
            if value.calendar_date is not None and not value.has_nonzero_time and not value.has_timezone:
                return value.calendar_date, None
        # datetime наследует date, поэтому сначала проверяем время.
        if isinstance(value, datetime):
            if value.time() == time.min:
                return value.date(), None
        elif isinstance(value, date):
            return value, None

    return None, DiagnosticCode.INVALID_VALUE_TYPE


def _decimal_value(value: CellScalar) -> Decimal | None:
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int) and not isinstance(value, bool):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    return None


def _cell_diagnostic(
    table: RawTable,
    row: RawRow,
    field: FieldConfig,
    severity: DiagnosticSeverity,
    code: DiagnosticCode,
    message: str,
    invalid_info: InvalidInfo | None = None,
) -> Diagnostic:
    column = table.columns[field.id]
    return Diagnostic(
        severity,
        code,
        message,
        source=table.source,
        path=table.path,
        sheet=table.sheet,
        row=row.number,
        column=column,
        cell_address=_cell_address(row.number, column),
        field_id=field.id,
        invalid_info=invalid_info,
    )


def _cell_address(row: int, column: int) -> str:
    if type(row) is not int or type(column) is not int or min(row, column) < 1:
        raise ValueError("Координаты ячейки должны быть целыми и больше нуля.")

    letters: list[str] = []
    while column:
        column, offset = divmod(column - 1, 26)
        letters.append(chr(ord("A") + offset))
    return "".join(reversed(letters)) + str(row)


def _new_numeric_context() -> Context:
    """Создать независимый арифметический контекст для одной сверки."""
    return Context(
        prec=28,
        rounding=ROUND_HALF_EVEN,
        Emin=-999999,
        Emax=999999,
        capitals=1,
        clamp=0,
        flags=[],
        traps=[
            Clamped,
            DivisionByZero,
            FloatOperation,
            InvalidOperation,
            Overflow,
            Underflow,
        ],
    )


def _calculate_numeric_change(
    context: Context,
    field: FieldConfig,
    before: NormalizedValue,
    after: NormalizedValue,
    *,
    key: Key,
    new_table: RawTable,
    new_row: int,
) -> tuple[Decimal | None, Decimal | None] | Diagnostic:
    """Вычислить разность и долю после проверки таблиц и нормализации."""
    if (
        field.role is not FieldRole.COMPARE
        or field.type is not FieldType.NUMBER
    ):
        return None, None
    if before is None or after is None:
        return None, None
    if not isinstance(before, Decimal) or not isinstance(after, Decimal):
        raise TypeError("Для расчёта требуются нормализованные числа Decimal.")
    if not before.is_finite() or not after.is_finite():
        raise ValueError("Для расчёта требуются конечные числа Decimal.")
    if before == after:
        return None, None

    calculate_percent = field.percent and not before.is_zero()
    percent = None
    operation = "subtract"
    try:
        delta = context.subtract(after, before)
        if calculate_percent:
            operation = "divide"
            percent = context.divide(delta, before)
    except (
        Clamped,
        DivisionByZero,
        InvalidOperation,
        Overflow,
        Underflow,
    ) as exc:
        column = new_table.columns[field.id]
        return Diagnostic(
            DiagnosticSeverity.ERROR,
            DiagnosticCode.NUMERIC_CALCULATION_ERROR,
            f"Ошибка операции {operation} для поля {field.id!r}: "
            f"{type(exc).__name__}.",
            source=new_table.source,
            path=new_table.path,
            sheet=new_table.sheet,
            row=new_row,
            column=column,
            cell_address=_cell_address(new_row, column),
            field_id=field.id,
            normalized_key=key,
        )
    return delta, percent
