from collections.abc import MutableMapping
from copy import deepcopy
from dataclasses import replace
from datetime import date, datetime
from decimal import (
    ROUND_FLOOR,
    Context,
    Decimal,
    DefaultContext,
    DivisionByZero,
    FloatOperation,
    Inexact,
    Overflow,
    getcontext,
    localcontext,
)
from types import MappingProxyType
from typing import cast
from unittest.mock import Mock

import pytest

import compare
from models import (
    ComparisonData,
    ComparisonSummary,
    DataSource,
    Diagnostic,
    DiagnosticCode,
    DiagnosticSeverity,
    ExcelCellError,
    FieldChange,
    FieldConfig,
    FieldRole,
    FieldType,
    FormulaCell,
    InvalidInfo,
    Key,
    NormalizedRecord,
    NormalizedValue,
    ProfileConfig,
    RawCell,
    RawRow,
    RawTable,
    TableConfig,
)


def _field(
    name: str, role: FieldRole, kind: FieldType, *, percent: bool = False
) -> FieldConfig:
    return FieldConfig(name, name, name, name, role, kind, percent)


_PROFILE = ProfileConfig(
    1,
    TableConfig("Архив", 2),
    TableConfig("Текущий", 4),
    (
        _field("sku", FieldRole.KEY, FieldType.TEXT),
        _field("name", FieldRole.COMPARE, FieldType.TEXT),
        _field("price", FieldRole.COMPARE, FieldType.NUMBER, percent=True),
        _field("delivery", FieldRole.COMPARE, FieldType.DATE),
        _field("quantity", FieldRole.COMPARE, FieldType.NUMBER),
        _field("note", FieldRole.INFO, FieldType.TEXT),
        _field("warehouse", FieldRole.INFO, FieldType.TEXT),
    ),
)


def _row(number: int, sku: RawCell = None, **values: RawCell) -> RawRow:
    cells: dict[str, RawCell] = {
        field.id: None for field in _PROFILE.fields
    }
    cells.update(sku=sku, **values)
    return RawRow(number, cells)


def _table(
    source: DataSource, *rows: RawRow, profile: ProfileConfig = _PROFILE
) -> RawTable:
    settings = profile.old if source is DataSource.OLD else profile.new
    start = 3 if source is DataSource.OLD else 27
    return RawTable(
        source,
        settings.sheet,
        {field.id: i for i, field in enumerate(profile.fields, start=start)},
        rows,
        path=f"{source.value}.xlsx",
    )


def _compare(
    old: RawTable,
    new: RawTable,
    *,
    profile: ProfileConfig = _PROFILE,
    allow_empty_new: bool = False,
) -> tuple[ComparisonData, tuple[Diagnostic, ...]]:
    result = compare.compare_tables(
        profile, old, new, allow_empty_new=allow_empty_new
    )
    assert result.success
    assert result.data is not None
    return result.data, result.diagnostics


def test_all_statuses_and_counts_use_normalized_records() -> None:
    old_date = date(2026, 12, 1)
    new_date = date(2026, 12, 2)
    cached = FormulaCell(None, "=A1")
    old = _table(
        DataSource.OLD,
        _row(
            3, " 001 ", name="abc", price=10, delivery=old_date, note="стар."
        ),
        _row(4, "003", note="выбыл"),
        _row(5, "004", quantity=Decimal("4.0"), delivery=old_date, note=7),
        _row(6),
    )
    new = _table(
        DataSource.NEW,
        _row(
            8, "004", quantity=4, delivery=datetime(2026, 12, 1), note="есть"
        ),
        _row(9, "002", note="прибыл"),
        _row(10, "001", name="ABC", price=12, delivery=new_date, note=cached),
        _row(11),
    )
    data, diagnostics = _compare(old, new)

    assert data.summary == ComparisonSummary(3, 3, 1, 1, 1, 1, 3)
    assert data.summary.old_rows == (
        data.summary.removed + data.summary.changed + data.summary.unchanged
    )
    assert data.summary.new_rows == (
        data.summary.added + data.summary.changed + data.summary.unchanged
    )
    assert data.summary.field_changes == sum(
        len(record.changes) for record in data.changed
    )
    added, = data.added
    removed, = data.removed
    changed, = data.changed
    assert (added.key, added.row, added.values["note"]) == (
        ("002",), 9, "прибыл"
    )
    assert (removed.key, removed.row, removed.values["note"]) == (
        ("003",), 4, "выбыл"
    )
    assert data.unchanged_keys == (("004",),)
    assert (changed.key, changed.old_row, changed.new_row) == (("001",), 3, 10)
    assert changed.changes == (
        FieldChange("name", "abc", "ABC"),
        FieldChange(
            "price", Decimal("10"), Decimal("12"), Decimal("2"), Decimal("0.2")
        ),
        FieldChange("delivery", old_date, new_date),
    )
    invalid = InvalidInfo(cached, DiagnosticCode.FORMULA_CACHE_MISSING)
    assert changed.info == {"note": invalid, "warehouse": None}
    diagnostic_context = [(d.source, d.row, d.code) for d in diagnostics]
    assert set(diagnostic_context) == {
        (DataSource.OLD, 5, DiagnosticCode.INVALID_VALUE_TYPE),
        (DataSource.NEW, 10, DiagnosticCode.FORMULA_CACHE_MISSING),
    }
    assert len(diagnostic_context) == 2
    assert all(d.severity is DiagnosticSeverity.WARNING for d in diagnostics)


def test_composite_keys_preserve_all_normalized_components() -> None:
    profile = replace(
        _PROFILE,
        fields=(
            _field("day", FieldRole.KEY, FieldType.DATE),
            _field("line", FieldRole.KEY, FieldType.NUMBER),
            *_PROFILE.fields,
        ),
    )
    day = date(2026, 12, 5)
    line = Decimal("1.0000000000000000000000000001")
    other_line = Decimal("1.0000000000000000000000000002")
    old = _table(
        DataSource.OLD,
        _row(3, " A|B ", day=day, line=Decimal("2.0"), quantity=1),
        _row(4, "01", day=day, line=line, quantity=1),
        profile=profile,
    )
    new = _table(
        DataSource.NEW,
        _row(5, "01", day=day, line=other_line, quantity=1),
        _row(6, "A|B", day=datetime(2026, 12, 5), line=2, quantity=2),
        profile=profile,
    )

    data, diagnostics = _compare(old, new, profile=profile)

    assert diagnostics == ()
    added, = data.added
    removed, = data.removed
    changed, = data.changed
    assert added.key == (day, other_line, "01")
    assert removed.key == (day, line, "01")
    assert changed.key == (day, Decimal("2"), "A|B")
    assert (changed.old_row, changed.new_row) == (3, 6)
    assert data.summary == ComparisonSummary(2, 2, 1, 1, 1, 0, 1)


def test_reordering_rows_preserves_classification() -> None:
    old = _table(DataSource.OLD, _row(3, "A", price=4), _row(4, "B", price=5))
    new = _table(DataSource.NEW, _row(5, "B", price=5), _row(6, "A", price=4))

    data, diagnostics = _compare(old, new)
    permuted, _ = _compare(
        replace(old, rows=old.rows[::-1]), replace(new, rows=new.rows[::-1])
    )

    assert diagnostics == ()
    expected_summary = ComparisonSummary(2, 2, 0, 0, 0, 2, 0)
    assert data.summary == permuted.summary == expected_summary
    expected_keys = {("A",), ("B",)}
    assert set(data.unchanged_keys) == expected_keys
    assert set(permuted.unchanged_keys) == expected_keys
    assert _compare(old, new) == (data, diagnostics)


@pytest.mark.parametrize(
    ("reverse_old", "rotate_new"),
    [(False, False), (True, False), (False, True), (True, True)],
    ids=["original", "old-permuted", "new-permuted", "both-permuted"],
)
def test_reordering_preserves_all_four_statuses(
    reverse_old: bool, rotate_new: bool
) -> None:
    old = _table(
        DataSource.OLD,
        _row(6, "R2", price=8, note="старое R2"),
        _row(4, "C1", name="До", price=20, note="старое C1"),
        _row(5, "U1", price=5, note="прежнее"),
        _row(3, "R1", price=9, note="старое R1"),
        _row(7),
        _row(8, "C2", price=4, note="старое C2"),
        _row(9, "U2", note=7),
    )
    new = _table(
        DataSource.NEW,
        _row(14, "A2", price=12, note="новое A2"),
        _row(15, "C2", price=4, quantity=3, note="новое C2"),
        _row(16, "U2", note="исправлено"),
        _row(13),
        _row(10, "A1", price=15, note="новое A1"),
        _row(11, "C1", name="После", price=25, note="новое C1"),
        _row(12, "U1", price=5, note="текущее"),
    )
    if reverse_old:
        old = replace(old, rows=old.rows[::-1])
    if rotate_new:
        new = replace(new, rows=new.rows[4:] + new.rows[:4])

    data, diagnostics = _compare(old, new)

    empty_fields = {
        "name": None, "delivery": None, "quantity": None, "warehouse": None,
    }
    assert {record.key: record for record in data.added} == {
        ("A2",): NormalizedRecord(
            ("A2",), 14,
            {
                **empty_fields, "sku": "A2", "price": Decimal(12),
                "note": "новое A2",
            },
        ),
        ("A1",): NormalizedRecord(
            ("A1",), 10,
            {
                **empty_fields, "sku": "A1", "price": Decimal(15),
                "note": "новое A1",
            },
        ),
    }
    assert {record.key: record for record in data.removed} == {
        ("R2",): NormalizedRecord(
            ("R2",), 6,
            {
                **empty_fields, "sku": "R2", "price": Decimal(8),
                "note": "старое R2",
            },
        ),
        ("R1",): NormalizedRecord(
            ("R1",), 3,
            {
                **empty_fields, "sku": "R1", "price": Decimal(9),
                "note": "старое R1",
            },
        ),
    }
    changed = {record.key: record for record in data.changed}
    assert changed.keys() == {("C1",), ("C2",)}
    c1, c2 = changed[("C1",)], changed[("C2",)]
    assert (c1.old_row, c1.new_row) == (4, 11)
    assert (c2.old_row, c2.new_row) == (8, 15)
    assert c1.changes == (
        FieldChange("name", "До", "После"),
        FieldChange(
            "price", Decimal(20), Decimal(25), Decimal(5), Decimal("0.25")
        ),
    )
    assert c2.changes == (FieldChange("quantity", None, Decimal(3)),)
    assert c1.info == {"note": "новое C1", "warehouse": None}
    assert c2.info == {"note": "новое C2", "warehouse": None}
    assert set(data.unchanged_keys) == {("U1",), ("U2",)}

    summary = data.summary
    assert summary == ComparisonSummary(6, 6, 2, 2, 2, 2, 3)
    assert (
        len(data.added), len(data.removed), len(data.changed),
        len(data.unchanged_keys),
    ) == (2, 2, 2, 2)
    assert summary.old_rows == (
        summary.removed + summary.changed + summary.unchanged
    )
    assert summary.new_rows == (
        summary.added + summary.changed + summary.unchanged
    )
    assert summary.field_changes == sum(len(r.changes) for r in data.changed)
    warning, = diagnostics
    assert warning.code is DiagnosticCode.INVALID_VALUE_TYPE
    assert warning.severity is DiagnosticSeverity.WARNING
    assert (warning.source, warning.path, warning.sheet) == (
        DataSource.OLD, "old.xlsx", "Архив"
    )
    assert (
        warning.row, warning.column, warning.cell_address, warning.field_id
    ) == (9, 8, "H9", "note")
    assert warning.invalid_info == InvalidInfo(
        7, DiagnosticCode.INVALID_VALUE_TYPE
    )

    if not reverse_old and not rotate_new:
        assert tuple(r.key for r in data.added) == (("A2",), ("A1",))
        assert tuple(r.key for r in data.removed) == (("R2",), ("R1",))
        assert tuple(r.key for r in data.changed) == (("C2",), ("C1",))
        assert data.unchanged_keys == (("U2",), ("U1",))


@pytest.mark.parametrize(
    "bad_sources",
    [{DataSource.OLD}, {DataSource.NEW}, {DataSource.OLD, DataSource.NEW}],
    ids=["old-error", "new-error", "both-errors"],
)
def test_preparation_checks_both_sources_and_preserves_warnings(
    bad_sources: set[DataSource], monkeypatch: pytest.MonkeyPatch
) -> None:
    calc = Mock(side_effect=AssertionError("Расчёт при ошибке подготовки"))
    monkeypatch.setattr(compare, "_calculate_numeric_change", calc)
    old_price = "bad" if DataSource.OLD in bad_sources else 10
    new_price = "bad" if DataSource.NEW in bad_sources else 12
    old = _table(
        DataSource.OLD,
        _row(3, "A", price=old_price, note=1),
        _row(4, "B", price=1),
    )
    new = _table(
        DataSource.NEW,
        _row(5, "A", price=new_price, note=2),
        _row(6, "B", price=2),
    )

    result = compare.compare_tables(_PROFILE, old, new)

    assert not result.success
    assert result.data is None
    actual = {
        (d.source, d.field_id, d.severity) for d in result.diagnostics
    }
    expected_errors = {
        (source, "price", DiagnosticSeverity.ERROR) for source in bad_sources
    }
    expected_warnings = {
        (source, "note", DiagnosticSeverity.WARNING) for source in DataSource
    }
    assert actual == expected_errors | expected_warnings
    assert all(
        d.code is DiagnosticCode.INVALID_VALUE_TYPE for d in result.diagnostics
    )
    assert len(result.diagnostics) == len(bad_sources) + 2
    calc.assert_not_called()


@pytest.mark.parametrize(
    "empty_rows", [False, True], ids=["no-rows", "null-rows"]
)
@pytest.mark.parametrize(
    ("old_empty", "new_empty", "allow_empty_new", "summary"),
    [
        (False, False, False, ComparisonSummary(1, 1, 0, 0, 0, 1, 0)),
        (False, False, True, ComparisonSummary(1, 1, 0, 0, 0, 1, 0)),
        (True, False, False, ComparisonSummary(0, 1, 1, 0, 0, 0, 0)),
        (True, False, True, ComparisonSummary(0, 1, 1, 0, 0, 0, 0)),
        (False, True, False, None),
        (False, True, True, ComparisonSummary(1, 0, 0, 1, 0, 0, 0)),
        (True, True, False, None),
        (True, True, True, ComparisonSummary(0, 0, 0, 0, 0, 0, 0)),
    ],
)
def test_empty_source_matrix(
    old_empty: bool,
    new_empty: bool,
    allow_empty_new: bool,
    summary: ComparisonSummary | None,
    empty_rows: bool,
) -> None:
    old_rows: tuple[RawRow, ...] = (_row(3, None if old_empty else "A"),)
    new_rows: tuple[RawRow, ...] = (_row(5, None if new_empty else "A"),)
    if not empty_rows:
        old_rows = () if old_empty else old_rows
        new_rows = () if new_empty else new_rows
    old = _table(DataSource.OLD, *old_rows)
    new = _table(DataSource.NEW, *new_rows)

    result = compare.compare_tables(
        _PROFILE, old, new, allow_empty_new=allow_empty_new
    )

    expected_diagnostics = [
        (
            table.source,
            table.path,
            table.sheet,
            DiagnosticCode.EMPTY_SOURCE,
            DiagnosticSeverity.WARNING,
        )
        for table, is_empty in ((old, old_empty), (new, new_empty))
        if is_empty
    ]
    if new_empty and not allow_empty_new:
        expected_diagnostics.append(
            (
                DataSource.NEW,
                "new.xlsx",
                "Текущий",
                DiagnosticCode.EMPTY_NEW_NOT_ALLOWED,
                DiagnosticSeverity.ERROR,
            )
        )
    actual_diagnostics = [
        (d.source, d.path, d.sheet, d.code, d.severity)
        for d in result.diagnostics
    ]
    assert set(actual_diagnostics) == set(expected_diagnostics)
    assert len(actual_diagnostics) == len(expected_diagnostics)
    assert all(
        d.row is d.column is d.cell_address is None for d in result.diagnostics
    )
    if summary is None:
        assert not result.success
        assert result.data is None
    else:
        assert result.success
        assert result.data is not None
        assert result.data.summary == summary
        assert result.data.changed == ()
        assert tuple(r.key for r in result.data.added) == (
            (("A",),) if summary.added else ()
        )
        assert tuple(r.key for r in result.data.removed) == (
            (("A",),) if summary.removed else ()
        )
        assert result.data.unchanged_keys == (
            (("A",),) if summary.unchanged else ()
        )


@pytest.mark.parametrize("bad_source", list(DataSource))
@pytest.mark.parametrize(
    "bad_structure", [False, True], ids=["bad-row", "bad-schema"]
)
def test_only_actually_empty_source_is_reported_when_other_source_fails(
    bad_source: DataSource, bad_structure: bool
) -> None:
    old = _table(DataSource.OLD)
    new = replace(_table(DataSource.NEW), path=None)
    broken = old if bad_source is DataSource.OLD else new
    bad_row = _row(7, price=2)
    if bad_structure:
        broken = replace(broken, columns={})
        expected_code = DiagnosticCode.INVALID_TABLE_STRUCTURE
    else:
        broken = replace(broken, rows=(bad_row,))
        expected_code = DiagnosticCode.EMPTY_KEY
    old, new = (broken, new) if bad_source is DataSource.OLD else (old, broken)

    result = compare.compare_tables(_PROFILE, old, new, allow_empty_new=True)

    assert result.data is None
    empty, = [
        d for d in result.diagnostics if d.code is DiagnosticCode.EMPTY_SOURCE
    ]
    actual_empty = new if bad_source is DataSource.OLD else old
    assert (empty.source, empty.path, empty.sheet) == (
        actual_empty.source, actual_empty.path, actual_empty.sheet
    )
    assert empty.severity is DiagnosticSeverity.WARNING
    assert {(d.source, d.code) for d in result.diagnostics} == {
        (bad_source, expected_code),
        (actual_empty.source, DiagnosticCode.EMPTY_SOURCE),
    }


def test_empty_new_needs_permission_even_if_old_preparation_fails() -> None:
    old = _table(DataSource.OLD, _row(3, price=1))
    new = _table(DataSource.NEW)

    result = compare.compare_tables(_PROFILE, old, new)

    assert result.data is None
    assert {d.code for d in result.diagnostics} == {
        DiagnosticCode.EMPTY_KEY,
        DiagnosticCode.EMPTY_SOURCE,
        DiagnosticCode.EMPTY_NEW_NOT_ALLOWED,
    }


@pytest.mark.parametrize("permission", ["false", 0, 1, None])
def test_empty_new_permission_rejects_non_boolean_values(
    permission: str | int | None,
) -> None:
    old = _table(DataSource.OLD, _row(3, "A"))
    new = _table(DataSource.NEW)

    with pytest.raises(TypeError, match="allow_empty_new"):
        compare.compare_tables(
            _PROFILE, old, new, allow_empty_new=cast(bool, permission)
        )


def test_missing_index_without_diagnostics_is_a_technical_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    old = _table(DataSource.OLD, _row(3, "A"))
    new = _table(DataSource.NEW, _row(5, "A"))
    build = compare._build_table_index

    def missing_new_index(
        profile: ProfileConfig, table: RawTable, source: DataSource
    ) -> compare._TableIndex:
        index = build(profile, table, source)
        if source is DataSource.NEW:
            return replace(index, records=None)
        return index

    monkeypatch.setattr(compare, "_build_table_index", missing_new_index)
    with pytest.raises(RuntimeError):
        compare.compare_tables(_PROFILE, old, new)


def test_missing_values_can_be_field_changes_without_arithmetic() -> None:
    old = _table(DataSource.OLD, _row(3, "A", quantity=7))
    new = _table(DataSource.NEW, _row(5, "A", price=Decimal("4.01")))

    data, _ = _compare(old, new)

    changed, = data.changed
    assert changed.changes == (
        FieldChange("price", None, Decimal("4.01")),
        FieldChange("quantity", Decimal("7"), None),
    )
    assert data.summary.field_changes == 2


_CONTEXT_PARAMETERS = ("prec", "rounding", "Emin", "Emax", "capitals", "clamp")


def _context_state(context: Context) -> tuple[object, ...]:
    return (
        *(getattr(context, name) for name in _CONTEXT_PARAMETERS),
        dict(context.traps),
        dict(context.flags),
    )


def _change_decimal_context(context: Context) -> None:
    context.prec = 2
    context.rounding = ROUND_FLOOR
    context.Emin = -1
    context.Emax = 1
    context.capitals = 0
    context.clamp = 1
    context.traps[Overflow] = False
    context.traps[Inexact] = True
    context.clear_flags()
    context.flags[DivisionByZero] = True


def _assert_overflow_blocks_comparison() -> None:
    old = _table(DataSource.OLD, _row(3, "A", price=Decimal("-9E+999999")))
    new = _table(DataSource.NEW, _row(8, "A", price=Decimal("9E+999999")))
    original = deepcopy((old, new))

    result = compare.compare_tables(_PROFILE, old, new)

    assert result.success is False
    assert result.data is None
    error, = result.diagnostics
    assert error.code is DiagnosticCode.NUMERIC_CALCULATION_ERROR
    assert error.severity is DiagnosticSeverity.ERROR
    assert "subtract" in error.message and "Overflow" in error.message
    assert (error.source, error.path, error.sheet) == (
        DataSource.NEW, "new.xlsx", "Текущий"
    )
    assert (error.row, error.column, error.cell_address) == (8, 29, "AC8")
    assert (error.field_id, error.normalized_key) == ("price", ("A",))
    assert (old, new) == original


def test_public_overflow_preserves_callers_decimal_context() -> None:
    with localcontext() as caller:
        _change_decimal_context(caller)
        original = _context_state(caller)

        _assert_overflow_blocks_comparison()

        assert getcontext() is caller
        assert _context_state(caller) == original


def test_public_comparison_is_independent_of_default_context() -> None:
    original = DefaultContext.copy()
    with localcontext() as caller:
        caller_state = _context_state(caller)
        try:
            _change_decimal_context(DefaultContext)
            modified = _context_state(DefaultContext)
            old = _table(DataSource.OLD, _row(3, "A", price=3))
            new = _table(DataSource.NEW, _row(8, "A", price=4))

            data, diagnostics = _compare(old, new)

            assert diagnostics == ()
            assert data.changed[0].changes == (
                FieldChange(
                    "price", Decimal(3), Decimal(4), Decimal(1),
                    Decimal("0.3333333333333333333333333333"),
                ),
            )
            assert _context_state(DefaultContext) == modified
            assert getcontext() is caller
            assert _context_state(caller) == caller_state

            _assert_overflow_blocks_comparison()

            assert _context_state(DefaultContext) == modified
            assert getcontext() is caller
            assert _context_state(caller) == caller_state
        finally:
            for name in _CONTEXT_PARAMETERS:
                setattr(DefaultContext, name, getattr(original, name))
            DefaultContext.traps = original.traps
            DefaultContext.flags = original.flags


@pytest.mark.parametrize(
    ("before", "after", "delta", "percent"),
    [
        ("-10", "-8", "2", "-0.2"),
        ("-0.00", "5", "5", None),
        (
            "3",
            "4.0000000000000000000000000005",
            "1.000000000000000000000000000",
            "0.3333333333333333333333333333",
        ),
    ],
)
def test_numeric_changes_use_approved_arithmetic_despite_caller_context(
    before: str, after: str, delta: str, percent: str | None
) -> None:
    old = _table(
        DataSource.OLD, _row(3, "A", price=Decimal(before), quantity=6)
    )
    new = _table(
        DataSource.NEW, _row(5, "A", price=Decimal(after), quantity=3)
    )
    expected = (
        FieldChange(
            "price",
            Decimal(before),
            Decimal(after),
            Decimal(delta),
            Decimal(percent) if percent is not None else None,
        ),
        FieldChange("quantity", Decimal("6"), Decimal("3"), Decimal("-3")),
    )

    with localcontext() as caller:
        caller.prec = 2
        caller.Emax = 2
        caller.rounding = ROUND_FLOOR
        caller.traps[Inexact] = True
        caller.clear_flags()
        caller.flags[FloatOperation] = True
        original_settings = repr(caller)

        data, diagnostics = _compare(old, new)

        assert getcontext() is caller
        assert repr(caller) == original_settings
    assert diagnostics == ()
    assert data.changed[0].changes == expected


def test_difference_after_28_digits_survives_public_comparison() -> None:
    before = Decimal("1.0000000000000000000000000001")
    after = Decimal("1.0000000000000000000000000002")
    old = _table(DataSource.OLD, _row(3, "A", quantity=before))
    new = _table(DataSource.NEW, _row(5, "A", quantity=after))

    data, _ = _compare(old, new)

    change, = data.changed[0].changes
    assert change == FieldChange("quantity", before, after, Decimal("1E-28"))
    assert change.before is before
    assert change.after is after


def test_equivalent_extreme_decimals_skip_arithmetic(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    old = _table(DataSource.OLD, _row(3, "A", price=Decimal("1E+1000000")))
    new = _table(DataSource.NEW, _row(5, "A", price=Decimal("1.0E+1000000")))
    calc = Mock(side_effect=AssertionError("Расчёт для равных значений"))
    monkeypatch.setattr(compare, "_calculate_numeric_change", calc)

    data, diagnostics = _compare(old, new)

    assert diagnostics == ()
    assert data.changed == ()
    assert data.unchanged_keys == (("A",),)
    calc.assert_not_called()


def test_each_comparison_shares_one_fresh_context_across_numeric_changes(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    old = _table(
        DataSource.OLD,
        _row(3, "A", name="a", price=3, quantity=4),
        _row(4, "B", price=4, delivery=date(2026, 12, 5)),
    )
    new = _table(
        DataSource.NEW,
        _row(5, "A", name="A", price=4, quantity=3),
        _row(6, "B", price=6, delivery=date(2026, 12, 6)),
    )
    contexts: list[Context] = []
    factory = compare._new_numeric_context

    def record_context() -> Context:
        context = factory()
        assert not any(context.flags.values())
        contexts.append(context)
        return context

    calculate = Mock(wraps=compare._calculate_numeric_change)
    monkeypatch.setattr(compare, "_new_numeric_context", record_context)
    monkeypatch.setattr(compare, "_calculate_numeric_change", calculate)

    first, _ = _compare(old, new)
    second, _ = _compare(old, new)
    blocked = compare.compare_tables(_PROFILE, old, _table(DataSource.NEW))

    assert first == second
    assert first.summary.field_changes == 5
    assert not blocked.success
    assert len(contexts) == 3
    assert len({id(context) for context in contexts}) == 3
    assert [call.args[0] for call in calculate.call_args_list] == [
        contexts[0],
        contexts[0],
        contexts[0],
        contexts[1],
        contexts[1],
        contexts[1],
    ]


def test_arithmetic_errors_accumulate_and_block_all_data() -> None:
    old = _table(
        DataSource.OLD,
        _row(3, "A", price=10),
        _row(4, "B", price=Decimal("1E-999999"), quantity=0),
        _row(5, "C", price=Decimal("-9E+999999"), note=False),
    )
    new = _table(
        DataSource.NEW,
        _row(7, "A", price=12),
        _row(
            8, "B", price=Decimal("1E+999999"), quantity=Decimal("1E-1000027")
        ),
        _row(9, "C", price=Decimal("9E+999999"), note=3),
        _row(10, "D", price=3),
    )
    original = deepcopy((old, new))

    result = compare.compare_tables(_PROFILE, old, new)

    assert (old, new) == original
    assert result.data is None
    assert not result.success
    errors = [
        d for d in result.diagnostics if d.severity is DiagnosticSeverity.ERROR
    ]
    warnings = [
        d for d in result.diagnostics
        if d.severity is DiagnosticSeverity.WARNING
    ]
    assert {(d.source, d.field_id, d.code) for d in warnings} == {
        (DataSource.OLD, "note", DiagnosticCode.INVALID_VALUE_TYPE),
        (DataSource.NEW, "note", DiagnosticCode.INVALID_VALUE_TYPE),
    }
    expected_errors: dict[tuple[Key, str], tuple[int, int, str, str, str]] = {
        (("B",), "price"): (8, 29, "AC8", "divide", "Overflow"),
        (("B",), "quantity"): (8, 31, "AE8", "subtract", "Underflow"),
        (("C",), "price"): (9, 29, "AC9", "subtract", "Overflow"),
    }
    assert len(errors) == len(expected_errors)
    actual_fields = {(d.normalized_key, d.field_id) for d in errors}
    assert actual_fields == expected_errors.keys()
    for error in errors:
        assert error.normalized_key is not None
        assert error.field_id is not None
        row, column, address, operation, signal = expected_errors[
            (error.normalized_key, error.field_id)
        ]
        assert error.code is DiagnosticCode.NUMERIC_CALCULATION_ERROR
        assert (error.source, error.path, error.sheet) == (
            DataSource.NEW, "new.xlsx", "Текущий"
        )
        assert (error.row, error.column, error.cell_address) == (
            row, column, address
        )
        assert operation in error.message and signal in error.message


@pytest.mark.parametrize(
    ("operation", "error"),
    [
        ("_build_table_index", ValueError),
        ("_calculate_numeric_change", FloatOperation),
    ],
)
def test_technical_exceptions_propagate_from_public_comparison(
    operation: str, error: type[Exception], monkeypatch: pytest.MonkeyPatch
) -> None:
    old = _table(DataSource.OLD, _row(3, "A", price=10))
    new = _table(DataSource.NEW, _row(5, "A", price=12))
    failure = error("Ошибка реализации")
    monkeypatch.setattr(compare, operation, Mock(side_effect=failure))

    with pytest.raises(error) as caught:
        compare.compare_tables(_PROFILE, old, new)

    assert caught.value is failure


def test_source_diagnostics_preserve_context_and_block_arithmetic(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    old = _table(
        DataSource.OLD,
        _row(3, "A", price=FormulaCell(10, "=5+5")),
        _row(9, " DUP "),
        _row(5, "DUP"),
        _row(7, "DUP "),
    )
    new = _table(
        DataSource.NEW,
        _row(10, "A", price=12),
        _row(11, "B", price=ExcelCellError("#DIV/0!")),
        _row(12, "C", note=42),
    )
    original = deepcopy((old, new))
    calculate = Mock(side_effect=AssertionError("Расчёт до проверки таблиц"))
    monkeypatch.setattr(compare, "_calculate_numeric_change", calculate)

    result = compare.compare_tables(_PROFILE, old, new)

    calculate.assert_not_called()
    assert result.success is False
    assert result.data is None
    assert (old, new) == original
    assert len(result.diagnostics) == 4
    by_code = {d.code: d for d in result.diagnostics}
    assert by_code.keys() == {
        DiagnosticCode.FORMULA_CACHED_VALUE,
        DiagnosticCode.DUPLICATE_KEY,
        DiagnosticCode.EXCEL_CELL_ERROR,
        DiagnosticCode.INVALID_VALUE_TYPE,
    }

    cached = by_code[DiagnosticCode.FORMULA_CACHED_VALUE]
    duplicate = by_code[DiagnosticCode.DUPLICATE_KEY]
    excel_error = by_code[DiagnosticCode.EXCEL_CELL_ERROR]
    invalid = by_code[DiagnosticCode.INVALID_VALUE_TYPE]
    for diagnostic in (cached, duplicate):
        assert (diagnostic.source, diagnostic.path, diagnostic.sheet) == (
            DataSource.OLD, "old.xlsx", "Архив"
        )
    for diagnostic in (excel_error, invalid):
        assert (diagnostic.source, diagnostic.path, diagnostic.sheet) == (
            DataSource.NEW, "new.xlsx", "Текущий"
        )
    for diagnostic, severity, row, column, address, field_id in (
        (cached, DiagnosticSeverity.WARNING, 3, 5, "E3", "price"),
        (duplicate, DiagnosticSeverity.ERROR, None, None, None, None),
        (excel_error, DiagnosticSeverity.ERROR, 11, 29, "AC11", "price"),
        (invalid, DiagnosticSeverity.WARNING, 12, 32, "AF12", "note"),
    ):
        assert diagnostic.severity is severity
        assert (
            diagnostic.row, diagnostic.column, diagnostic.cell_address,
            diagnostic.field_id,
        ) == (row, column, address, field_id)
    assert duplicate.normalized_key == ("DUP",)
    assert duplicate.conflicting_rows == (5, 7, 9)
    assert invalid.invalid_info == InvalidInfo(
        42, DiagnosticCode.INVALID_VALUE_TYPE
    )


def test_result_owns_read_only_mappings_independent_of_inputs() -> None:
    old = _table(
        DataSource.OLD, _row(3, "A", quantity=1), _row(4, "R", note="удалён")
    )
    new = _table(
        DataSource.NEW,
        _row(5, "A", quantity=2, note="обновлён"),
        _row(6, "N", note="добавлен"),
    )
    original = deepcopy((old, new))

    data, _ = _compare(old, new)

    assert (old, new) == original
    for table in (old, new):
        columns = cast(dict[str, int], table.columns)
        columns["note"] = 100
        for row in table.rows:
            cells = cast(dict[str, RawCell], row.cells)
            cells.update(note="перезаписан", quantity=99)

    added, = data.added
    removed, = data.removed
    changed, = data.changed
    assert added.values["note"] == "добавлен"
    assert removed.values["note"] == "удалён"
    assert changed.info == {"note": "обновлён", "warehouse": None}
    assert changed.changes == (
        FieldChange("quantity", Decimal("1"), Decimal("2"), Decimal("1")),
    )
    for mapping in (added.values, removed.values, changed.info):
        assert isinstance(mapping, MappingProxyType)
        writable = cast(
            MutableMapping[str, NormalizedValue | InvalidInfo], mapping
        )
        with pytest.raises(TypeError):
            writable["note"] = "перезаписан"
