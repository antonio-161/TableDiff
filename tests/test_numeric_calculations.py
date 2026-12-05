from datetime import date
from decimal import (
    ROUND_FLOOR,
    ROUND_HALF_EVEN,
    Clamped,
    Context,
    Decimal,
    DecimalException,
    DefaultContext,
    DivisionByZero,
    FloatOperation,
    Inexact,
    InvalidOperation,
    Overflow,
    Rounded,
    Subnormal,
    Underflow,
    getcontext,
    localcontext,
)
from typing import cast
from unittest.mock import Mock

import pytest

import compare
from models import (
    DataSource,
    Diagnostic,
    DiagnosticCode,
    DiagnosticSeverity,
    FieldConfig,
    FieldRole,
    FieldType,
    Key,
    NormalizedValue,
    RawRow,
    RawTable,
)


def _calculate(
    before: NormalizedValue,
    after: NormalizedValue,
    *,
    percent: bool = True,
    field_type: FieldType = FieldType.NUMBER,
    role: FieldRole = FieldRole.COMPARE,
    context: Context | None = None,
    path: str | None = "new.xlsx",
) -> tuple[Decimal | None, Decimal | None] | Diagnostic:
    if context is None:
        context = compare._new_numeric_context()
    key: Key = ("0007", Decimal("2"))
    field = FieldConfig(
        "price", "Цена", "Цена", "Price", role, field_type, percent
    )
    row = RawRow(12, {"sku": "0007", "line": Decimal("2"), "price": after})
    table = RawTable(
        DataSource.NEW,
        "Цены",
        {"sku": 1, "line": 2, "price": 28},
        (row,),
        path,
    )
    return compare._calculate_numeric_change(
        context,
        field,
        before,
        after,
        key=key,
        new_table=table,
        new_row=row.number,
    )


def _assert_context_settings(context: Context) -> None:
    assert context.prec == 28
    assert context.rounding == ROUND_HALF_EVEN
    assert (context.Emin, context.Emax) == (-999999, 999999)
    assert (context.capitals, context.clamp) == (1, 0)
    assert context.traps == {
        Clamped: True,
        DivisionByZero: True,
        FloatOperation: True,
        InvalidOperation: True,
        Overflow: True,
        Underflow: True,
        Inexact: False,
        Rounded: False,
        Subnormal: False,
    }
    assert not any(context.flags.values())


def _context_state(context: Context) -> tuple[object, ...]:
    return (
        context.prec,
        context.rounding,
        context.Emin,
        context.Emax,
        context.capitals,
        context.clamp,
        context.traps.copy(),
        context.flags.copy(),
    )


def _change_context_settings(context: Context) -> None:
    context.prec = 2
    context.rounding = ROUND_FLOOR
    context.Emin = -1
    context.Emax = 1
    context.capitals = 0
    context.clamp = 1
    context.traps[Overflow] = False
    context.traps[Inexact] = True
    context.traps[FloatOperation] = False
    context.clear_flags()
    context.flags[DivisionByZero] = True


def test_decimal_context_has_approved_settings_and_fresh_state() -> None:
    first = compare._new_numeric_context()
    _assert_context_settings(first)
    assert _calculate(Decimal("3"), Decimal("4"), context=first) == (
        Decimal("1"),
        Decimal("0.3333333333333333333333333333"),
    )
    assert first.flags[Inexact]
    assert first.flags[Rounded]
    first.prec = 2
    first.traps[Inexact] = True

    second = compare._new_numeric_context()
    assert second is not first
    _assert_context_settings(second)


def test_decimal_context_is_independent_of_default_context() -> None:
    original = DefaultContext.copy()
    try:
        _change_context_settings(DefaultContext)
        modified = _context_state(DefaultContext)
        context = compare._new_numeric_context()
        _assert_context_settings(context)
        assert _calculate(Decimal("3"), Decimal("4"), context=context) == (
            Decimal("1"),
            Decimal("0.3333333333333333333333333333"),
        )
        error = _calculate(
            Decimal("-9E+999999"), Decimal("9E+999999"), context=context
        )
        assert isinstance(error, Diagnostic)
        assert error.code is DiagnosticCode.NUMERIC_CALCULATION_ERROR
        assert "Overflow" in error.message
        assert _context_state(DefaultContext) == modified
    finally:
        DefaultContext.prec = original.prec
        DefaultContext.rounding = original.rounding
        DefaultContext.Emin = original.Emin
        DefaultContext.Emax = original.Emax
        DefaultContext.capitals = original.capitals
        DefaultContext.clamp = original.clamp
        DefaultContext.traps = original.traps
        DefaultContext.flags = original.flags


@pytest.mark.parametrize("overflow", [False, True], ids=["success", "error"])
def test_calculation_preserves_callers_decimal_context(overflow: bool) -> None:
    with localcontext() as caller:
        _change_context_settings(caller)
        original = _context_state(caller)
        if overflow:
            result = _calculate(Decimal("-9E+999999"), Decimal("9E+999999"))
            assert isinstance(result, Diagnostic)
            assert result.code is DiagnosticCode.NUMERIC_CALCULATION_ERROR
            assert "Overflow" in result.message
        else:
            assert _calculate(Decimal("3E+100"), Decimal("4E+100")) == (
                Decimal("1E+100"),
                Decimal("0.3333333333333333333333333333"),
            )
        assert getcontext() is caller
        assert _context_state(caller) == original


@pytest.mark.parametrize(
    ("before", "after", "percent", "delta", "fraction"),
    [
        ("10", "12", True, "2", "0.2"),
        ("10", "8", True, "-2", "-0.2"),
        ("-10", "-8", True, "2", "-0.2"),
        ("-10", "-12", True, "-2", "0.2"),
        ("-5", "5", True, "10", "-2"),
        ("5", "0", True, "-5", "-1"),
        ("0", "5", True, "5", None),
        ("-0.00", "5", True, "5", None),
        ("-10", "-8", False, "2", None),
    ],
)
def test_delta_and_optional_percent(
    before: str, after: str, percent: bool, delta: str, fraction: str | None
) -> None:
    assert _calculate(Decimal(before), Decimal(after), percent=percent) == (
        Decimal(delta),
        Decimal(fraction) if fraction is not None else None,
    )


@pytest.mark.parametrize(
    ("before", "after"),
    [(None, Decimal("5")), (Decimal("5"), None), (None, None)],
)
def test_calculations_skip_missing_values(
    before: Decimal | None, after: Decimal | None
) -> None:
    assert _calculate(before, after) == (None, None)


@pytest.mark.parametrize(
    ("field_type", "before", "after"),
    [
        (FieldType.TEXT, "001", "002"),
        (FieldType.DATE, date(2026, 12, 1), date(2026, 12, 2)),
    ],
)
def test_calculations_skip_nonnumeric_fields(
    field_type: FieldType, before: NormalizedValue, after: NormalizedValue
) -> None:
    assert _calculate(before, after, field_type=field_type, percent=False) == (
        None,
        None,
    )


@pytest.mark.parametrize("role", [FieldRole.KEY, FieldRole.INFO])
def test_calculations_skip_numeric_fields_outside_compare(
    role: FieldRole,
) -> None:
    assert _calculate(
        Decimal("1"), Decimal("2"), role=role, percent=False
    ) == (None, None)


def test_disabled_percent_skips_division_that_would_overflow() -> None:
    context = compare._new_numeric_context()
    assert _calculate(
        Decimal("1E-999999"),
        Decimal("1E+999999"),
        percent=False,
        context=context,
    ) == (
        Decimal("1E+999999"),
        None,
    )
    assert not context.flags[Overflow]


@pytest.mark.parametrize(
    ("before", "after"),
    [
        ("1.00", "1"),
        ("1.0E+1000000", "1E+1000000"),
        ("1.0E-1000027", "1E-1000027"),
        ("0E+1000000", "-0E+1000000"),
    ],
)
def test_equal_decimals_skip_arithmetic(before: str, after: str) -> None:
    context = compare._new_numeric_context()
    assert _calculate(Decimal(before), Decimal(after), context=context) == (
        None,
        None,
    )
    assert not any(context.flags.values())


def test_calculation_preserves_digits_after_context_precision() -> None:
    before = Decimal("1.0000000000000000000000000001")
    after = Decimal("1.0000000000000000000000000002")
    before_parts, after_parts = before.as_tuple(), after.as_tuple()

    assert _calculate(before, after, percent=False) == (Decimal("1E-28"), None)
    assert (before.as_tuple(), after.as_tuple()) == (before_parts, after_parts)


@pytest.mark.parametrize(
    ("after", "expected"),
    [
        ("4.0000000000000000000000000005", "1.000000000000000000000000000"),
        ("4.0000000000000000000000000015", "1.000000000000000000000000002"),
    ],
    ids=["round-down-to-even", "round-up-to-even"],
)
def test_subtract_rounds_midpoints_to_even(after: str, expected: str) -> None:
    context = compare._new_numeric_context()
    assert _calculate(
        Decimal("3"), Decimal(after), percent=False, context=context
    ) == (Decimal(expected), None)
    assert context.flags[Inexact]
    assert context.flags[Rounded]


def test_percent_uses_the_already_rounded_delta() -> None:
    # Exact subtraction gives 1 + 5E-28. Its quotient by 3 would round
    # to 0.3333333333333333333333333335 at 28 significant digits.
    assert _calculate(
        Decimal("3"), Decimal("4.0000000000000000000000000005")
    ) == (
        Decimal("1.000000000000000000000000000"),
        Decimal("0.3333333333333333333333333333"),
    )


def test_calculation_accepts_an_exact_subnormal_delta() -> None:
    context = compare._new_numeric_context()
    assert _calculate(
        Decimal("1E-1000000"), Decimal("2E-1000000"), context=context
    ) == (Decimal("1E-1000000"), Decimal("1"))
    assert context.flags[Subnormal]
    assert not context.flags[Inexact]
    assert not context.flags[Underflow]


@pytest.mark.parametrize(
    ("before", "after", "operation", "signal"),
    [
        ("-9E+999999", "9E+999999", "subtract", Overflow),
        ("0", "1E-1000027", "subtract", Underflow),
        ("1E-999999", "1E+999999", "divide", Overflow),
    ],
    ids=["subtraction-overflow", "subtraction-underflow", "division-overflow"],
)
def test_real_arithmetic_errors_return_only_a_blocking_diagnostic(
    before: str, after: str, operation: str, signal: type[DecimalException]
) -> None:
    context = compare._new_numeric_context()
    result = _calculate(Decimal(before), Decimal(after), context=context)

    assert isinstance(result, Diagnostic)
    assert result.code is DiagnosticCode.NUMERIC_CALCULATION_ERROR
    assert result.severity is DiagnosticSeverity.ERROR
    assert operation in result.message
    assert signal.__name__ in result.message
    assert context.flags[signal]
    if signal is Underflow:
        assert context.flags[Clamped]
    assert result.source is DataSource.NEW
    assert result.path == "new.xlsx"
    assert result.sheet == "Цены"
    assert result.row == 12
    assert result.column == 28
    assert result.cell_address == "AB12"
    assert result.field_id == "price"
    assert result.normalized_key == ("0007", Decimal("2"))


@pytest.mark.parametrize("signal", [Clamped, DivisionByZero, InvalidOperation])
def test_injected_decimal_signals_are_blocking(
    signal: type[DecimalException],
) -> None:
    context = Mock(spec=Context, wraps=compare._new_numeric_context())
    context.divide.side_effect = signal
    result = _calculate(
        Decimal("3"), Decimal("4"), context=cast(Context, context), path=None
    )

    assert isinstance(result, Diagnostic)
    assert result.code is DiagnosticCode.NUMERIC_CALCULATION_ERROR
    assert result.severity is DiagnosticSeverity.ERROR
    assert "divide" in result.message
    assert signal.__name__ in result.message
    assert result.path is None


@pytest.mark.parametrize("error", [FloatOperation, RuntimeError])
def test_technical_arithmetic_errors_propagate(error: type[Exception]) -> None:
    context = Mock(spec=Context, wraps=compare._new_numeric_context())
    context.subtract.side_effect = error
    with pytest.raises(error):
        _calculate(Decimal("3"), Decimal("4"), context=cast(Context, context))


def test_numeric_calculation_rejects_unnormalized_operands() -> None:
    with pytest.raises(TypeError):
        _calculate("3", Decimal("4"))
    with pytest.raises(ValueError):
        _calculate(Decimal("3"), Decimal("NaN"))
