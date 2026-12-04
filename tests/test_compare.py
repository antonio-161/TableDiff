from datetime import date, datetime, time, timedelta
from decimal import (
    ROUND_DOWN,
    ROUND_UP,
    Decimal,
    DivisionByZero,
    FloatOperation,
    Inexact,
    Rounded,
    getcontext,
    localcontext,
)

import pytest

import compare
from models import (
    DataSource,
    Diagnostic,
    DiagnosticCode,
    DiagnosticSeverity,
    ExcelCellError,
    FieldConfig,
    FieldRole,
    FieldType,
    FormulaCell,
    InvalidInfo,
    NormalizedValue,
    RawCell,
    RawRow,
    RawTable,
)


def _field(field_type: FieldType, role: FieldRole) -> FieldConfig:
    return FieldConfig("item", "Позиция", "Код", "SKU", role, field_type)


def _normalize(
    raw: RawCell, field_type: FieldType, role: FieldRole
) -> tuple[NormalizedValue | InvalidInfo, tuple[Diagnostic, ...]]:
    row = RawRow(7, {"item": raw})
    table = RawTable(
        DataSource.NEW, "Заказы", {"item": 28}, (row,), path="new.xlsx"
    )
    return compare._normalize_cell(table, row, _field(field_type, role))


def _assert_invalid(
    value: NormalizedValue | InvalidInfo,
    diagnostic: Diagnostic,
    role: FieldRole,
    raw: RawCell,
    code: DiagnosticCode,
) -> None:
    assert diagnostic.code is code
    assert diagnostic.message
    if role is FieldRole.INFO:
        assert diagnostic.severity is DiagnosticSeverity.WARNING
        assert isinstance(value, InvalidInfo)
        assert value.raw is raw
        assert value.reason is code
        assert diagnostic.invalid_info == value
    else:
        assert diagnostic.severity is DiagnosticSeverity.ERROR
        assert value is None
        assert diagnostic.invalid_info is None


@pytest.mark.parametrize(
    ("role", "expected"),
    [
        (FieldRole.KEY, "00Ab\t  Cd"),
        (FieldRole.COMPARE, "\u00a000Ab\t  Cd \n"),
        (FieldRole.INFO, "\u00a000Ab\t  Cd \n"),
    ],
)
def test_text_strips_only_key_edges(role: FieldRole, expected: str) -> None:
    assert _normalize("\u00a000Ab\t  Cd \n", FieldType.TEXT, role) == (
        expected, ()
    )


@pytest.mark.parametrize("raw", ["", " \t\n\u00a0"])
def test_empty_text_key_is_blocking(raw: str) -> None:
    value, (diagnostic,) = _normalize(raw, FieldType.TEXT, FieldRole.KEY)
    _assert_invalid(
        value, diagnostic, FieldRole.KEY, raw, DiagnosticCode.EMPTY_KEY
    )


def test_text_zero_is_a_valid_key() -> None:
    assert _normalize("0", FieldType.TEXT, FieldRole.KEY) == ("0", ())


@pytest.mark.parametrize("role", [FieldRole.COMPARE, FieldRole.INFO])
@pytest.mark.parametrize("raw", ["", " \t\n\u00a0", "0"])
def test_non_key_text_preserves_empty_spaces_and_zero(
    role: FieldRole, raw: str
) -> None:
    assert _normalize(raw, FieldType.TEXT, role) == (raw, ())


@pytest.mark.parametrize("field_type", list(FieldType))
def test_none_is_an_empty_key(field_type: FieldType) -> None:
    value, (diagnostic,) = _normalize(None, field_type, FieldRole.KEY)
    _assert_invalid(
        value, diagnostic, FieldRole.KEY, None, DiagnosticCode.EMPTY_KEY
    )


@pytest.mark.parametrize("field_type", list(FieldType))
@pytest.mark.parametrize("role", [FieldRole.COMPARE, FieldRole.INFO])
def test_none_remains_missing_outside_key(
    field_type: FieldType, role: FieldRole
) -> None:
    assert _normalize(None, field_type, role) == (None, ())


@pytest.mark.parametrize("role", list(FieldRole))
@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        (0, Decimal("0")),
        (-2, Decimal("-2")),
        (0.1, Decimal("0.1")),
        (-0.125, Decimal("-0.125")),
        (-0.0, Decimal("-0.0")),
        (Decimal("10.0200"), Decimal("10.0200")),
    ],
)
def test_numbers_preserve_decimal_value(
    role: FieldRole, raw: RawCell, expected: Decimal
) -> None:
    value, diagnostics = _normalize(raw, FieldType.NUMBER, role)

    assert isinstance(value, Decimal)
    assert value.as_tuple() == expected.as_tuple()
    assert diagnostics == ()


@pytest.mark.parametrize(
    ("precision", "rounding"), [(3, ROUND_UP), (10, ROUND_DOWN)]
)
def test_decimal_normalization_preserves_precision_and_caller_context(
    precision: int, rounding: str
) -> None:
    left = Decimal("1.234567890123456789012345678901")
    right = Decimal("1.234567890123456789012345678902")
    integer = 12345678901234567890123456789012
    exact_integer = Decimal("12345678901234567890123456789012")
    exact_float = Decimal("4.2E-20")

    with localcontext(
        prec=precision, rounding=rounding, Emax=9, Emin=-9
    ) as ctx:
        ctx.traps[Inexact] = True
        ctx.traps[Rounded] = True
        ctx.traps[FloatOperation] = True
        ctx.flags[DivisionByZero] = True
        snapshot = repr(ctx)

        first, first_diagnostics = _normalize(
            left, FieldType.NUMBER, FieldRole.KEY
        )
        second, second_diagnostics = _normalize(
            right, FieldType.NUMBER, FieldRole.KEY
        )
        assert first == left
        assert second == right
        assert first != second
        assert first_diagnostics == second_diagnostics == ()
        assert _normalize(integer, FieldType.NUMBER, FieldRole.KEY) == (
            exact_integer, ()
        )
        assert _normalize(4.2e-20, FieldType.NUMBER, FieldRole.KEY) == (
            exact_float, ()
        )
        assert getcontext() is ctx
        assert repr(ctx) == snapshot


@pytest.mark.parametrize("role", list(FieldRole))
@pytest.mark.parametrize("raw", [date(2024, 2, 29), datetime(2024, 2, 29)])
def test_calendar_date_and_midnight_normalize_to_date(
    role: FieldRole, raw: RawCell
) -> None:
    value, diagnostics = _normalize(raw, FieldType.DATE, role)

    assert type(value) is date
    assert value == date(2024, 2, 29)
    assert diagnostics == ()


@pytest.mark.parametrize("role", list(FieldRole))
@pytest.mark.parametrize(
    ("field_type", "raw"),
    [
        (FieldType.TEXT, True),
        (FieldType.TEXT, 0),
        (FieldType.TEXT, 1.5),
        (FieldType.TEXT, Decimal("001")),
        (FieldType.NUMBER, False),
        (FieldType.NUMBER, "0"),
        (FieldType.NUMBER, ""),
        (FieldType.NUMBER, " \t"),
        (FieldType.NUMBER, float("nan")),
        (FieldType.NUMBER, float("inf")),
        (FieldType.NUMBER, float("-inf")),
        (FieldType.NUMBER, Decimal("NaN")),
        (FieldType.NUMBER, Decimal("sNaN")),
        (FieldType.NUMBER, Decimal("Infinity")),
        (FieldType.NUMBER, Decimal("-Infinity")),
        (FieldType.DATE, False),
        (FieldType.DATE, "2024-02-29"),
        (FieldType.DATE, 45351),
        (FieldType.DATE, time(0)),
        (FieldType.DATE, timedelta(days=1)),
        (FieldType.DATE, datetime(2024, 2, 29, 1)),
        (FieldType.DATE, datetime(2024, 2, 29, minute=1)),
        (FieldType.DATE, datetime(2024, 2, 29, second=1)),
        (FieldType.DATE, datetime(2024, 2, 29, microsecond=1)),
    ],
)
def test_invalid_types_have_role_specific_diagnostics(
    role: FieldRole, field_type: FieldType, raw: RawCell
) -> None:
    value, (diagnostic,) = _normalize(raw, field_type, role)
    _assert_invalid(
        value, diagnostic, role, raw, DiagnosticCode.INVALID_VALUE_TYPE
    )


@pytest.mark.parametrize("role", list(FieldRole))
@pytest.mark.parametrize(
    ("field_type", "raw", "expected"),
    [
        (FieldType.TEXT, FormulaCell("00Ab", '="00Ab"'), "00Ab"),
        (FieldType.NUMBER, FormulaCell(0, "=1-1"), Decimal("0")),
        (
            FieldType.DATE,
            FormulaCell(datetime(2024, 2, 29)),
            date(2024, 2, 29),
        ),
    ],
)
def test_available_formula_cache_keeps_normalized_value(
    role: FieldRole,
    field_type: FieldType,
    raw: FormulaCell,
    expected: NormalizedValue,
) -> None:
    value, (diagnostic,) = _normalize(raw, field_type, role)

    assert value == expected
    assert type(value) is type(expected)
    assert diagnostic.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert diagnostic.severity is DiagnosticSeverity.WARNING
    assert diagnostic.invalid_info is None


@pytest.mark.parametrize("role", [FieldRole.COMPARE, FieldRole.INFO])
def test_explicit_empty_text_cache_remains_empty_text(role: FieldRole) -> None:
    raw = FormulaCell("", '=""')
    value, (diagnostic,) = _normalize(raw, FieldType.TEXT, role)

    assert value == ""
    assert diagnostic.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert diagnostic.severity is DiagnosticSeverity.WARNING
    assert diagnostic.invalid_info is None


@pytest.mark.parametrize("role", list(FieldRole))
@pytest.mark.parametrize(
    ("raw", "code", "excel_code"),
    [
        (FormulaCell(None, "=A1"), DiagnosticCode.FORMULA_CACHE_MISSING, None),
        (ExcelCellError("#REF!"), DiagnosticCode.EXCEL_CELL_ERROR, "#REF!"),
        (
            FormulaCell(ExcelCellError("#DIV/0!"), "=1/0"),
            DiagnosticCode.EXCEL_CELL_ERROR,
            "#DIV/0!",
        ),
    ],
)
def test_unusable_cell_has_only_its_specific_diagnostic(
    role: FieldRole, raw: RawCell, code: DiagnosticCode, excel_code: str | None
) -> None:
    value, (diagnostic,) = _normalize(raw, FieldType.NUMBER, role)
    _assert_invalid(value, diagnostic, role, raw, code)
    if excel_code is not None:
        assert excel_code in diagnostic.message


@pytest.mark.parametrize("role", list(FieldRole))
def test_wrong_cache_type_keeps_both_diagnostics(role: FieldRole) -> None:
    raw = FormulaCell("0", '="0"')
    value, (cached, invalid) = _normalize(raw, FieldType.NUMBER, role)

    assert cached.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert cached.severity is DiagnosticSeverity.WARNING
    assert cached.invalid_info is None
    _assert_invalid(
        value, invalid, role, raw, DiagnosticCode.INVALID_VALUE_TYPE
    )


def test_empty_text_cache_is_still_empty_key() -> None:
    raw = FormulaCell("", '=""')
    value, (cached, invalid) = _normalize(raw, FieldType.TEXT, FieldRole.KEY)

    assert cached.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert cached.severity is DiagnosticSeverity.WARNING
    _assert_invalid(
        value, invalid, FieldRole.KEY, raw, DiagnosticCode.EMPTY_KEY
    )


def test_formula_warning_and_invalid_value_keep_cell_context() -> None:
    raw = FormulaCell("0", '="0"')
    value, (cached, invalid) = _normalize(
        raw, FieldType.NUMBER, FieldRole.INFO
    )

    assert cached.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert invalid.code is DiagnosticCode.INVALID_VALUE_TYPE
    for diagnostic in (cached, invalid):
        assert diagnostic.message
        assert diagnostic.source is DataSource.NEW
        assert diagnostic.path == "new.xlsx"
        assert diagnostic.sheet == "Заказы"
        assert diagnostic.row == 7
        assert diagnostic.column == 28
        assert diagnostic.cell_address == "AB7"
        assert diagnostic.field_id == "item"
    assert invalid.invalid_info == value


@pytest.mark.parametrize(
    ("column", "address"),
    [
        (1, "A3"),
        (26, "Z3"),
        (27, "AA3"),
        (52, "AZ3"),
        (53, "BA3"),
        (702, "ZZ3"),
        (703, "AAA3"),
        (16384, "XFD3"),
    ],
)
def test_diagnostic_address_matches_source_coordinates(
    column: int, address: str
) -> None:
    row = RawRow(3, {"item": None})
    table = RawTable(DataSource.OLD, "Архив", {"item": column}, (row,))

    _, (diagnostic,) = compare._normalize_cell(
        table, row, _field(FieldType.TEXT, FieldRole.KEY)
    )

    assert diagnostic.source is DataSource.OLD
    assert diagnostic.path is None
    assert diagnostic.sheet == "Архив"
    assert diagnostic.row == 3
    assert diagnostic.column == column
    assert diagnostic.cell_address == address


@pytest.mark.parametrize(
    ("role", "severity"),
    [
        (FieldRole.KEY, DiagnosticSeverity.ERROR),
        (FieldRole.COMPARE, DiagnosticSeverity.ERROR),
        (FieldRole.INFO, DiagnosticSeverity.WARNING),
    ],
)
def test_normalization_does_not_modify_input_on_diagnostics(
    role: FieldRole, severity: DiagnosticSeverity
) -> None:
    raw = FormulaCell(" 001 ", '=" 001 "')
    cells: dict[str, RawCell] = {"item": raw, "date": None}
    columns = {"item": 27, "date": 2}
    row = RawRow(4, cells)
    table = RawTable(DataSource.OLD, "Книга", columns, (row,))
    field = _field(FieldType.NUMBER, role)

    _, (cached, invalid) = compare._normalize_cell(table, row, field)

    assert cached.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert invalid.code is DiagnosticCode.INVALID_VALUE_TYPE
    assert invalid.severity is severity
    assert cells == {"item": FormulaCell(" 001 ", '=" 001 "'), "date": None}
    assert cells["item"] is raw
    assert columns == {"item": 27, "date": 2}
    expected_row = RawRow(
        4, {"item": FormulaCell(" 001 ", '=" 001 "'), "date": None}
    )
    assert table == RawTable(
        DataSource.OLD, "Книга", {"item": 27, "date": 2}, (expected_row,)
    )
    assert field == _field(FieldType.NUMBER, role)


def test_normalization_does_not_write_back_trimmed_key() -> None:
    cells: dict[str, RawCell] = {"item": " \t001 "}
    columns = {"item": 27}
    row = RawRow(4, cells)
    table = RawTable(DataSource.OLD, "Книга", columns, (row,))

    assert compare._normalize_cell(
        table, row, _field(FieldType.TEXT, FieldRole.KEY)
    ) == ("001", ())
    assert cells == {"item": " \t001 "}
    assert columns == {"item": 27}
    assert table == RawTable(
        DataSource.OLD, "Книга", {"item": 27},
        (RawRow(4, {"item": " \t001 "}),),
    )


def test_unexpected_cell_access_error_propagates() -> None:
    failure = ValueError("сбой чтения отображения")

    class BrokenCells(dict[str, RawCell]):
        def __getitem__(self, key: str) -> RawCell:
            raise failure

    row = RawRow(7, BrokenCells())
    table = RawTable(DataSource.NEW, "Заказы", {"item": 28}, (row,))

    with pytest.raises(ValueError) as caught:
        compare._normalize_cell(
            table, row, _field(FieldType.NUMBER, FieldRole.INFO)
        )

    assert caught.value is failure
