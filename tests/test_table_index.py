from collections.abc import Mapping, MutableMapping
from copy import deepcopy
from dataclasses import replace
from datetime import date, datetime, timedelta, timezone
from decimal import (
    ROUND_DOWN,
    Decimal,
    DivisionByZero,
    FloatOperation,
    getcontext,
    localcontext,
)
from types import MappingProxyType
from typing import cast

import pytest

import compare
from models import (
    DataSource,
    DiagnosticCode,
    DiagnosticSeverity,
    ExcelCellError,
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
    RawCell,
    RawRow,
    RawTable,
    TableConfig,
)


def _profile(*key_types: FieldType) -> ProfileConfig:
    keys: list[FieldConfig] = []
    for number, kind in enumerate(key_types or (FieldType.TEXT,), start=1):
        field_id = f"key{number}"
        keys.append(
            FieldConfig(
                field_id, field_id, field_id, field_id, FieldRole.KEY, kind
            )
        )
    fields = (
        *keys,
        FieldConfig(
            "amount", "Сумма", "Было", "Стало",
            FieldRole.COMPARE, FieldType.NUMBER,
        ),
        FieldConfig(
            "note", "Имя", "Имя", "Имя", FieldRole.INFO, FieldType.TEXT
        ),
    )
    return ProfileConfig(
        1, TableConfig("Архив", 2, 12), TableConfig("Текущий", 4), fields
    )


def _row(
    number: int, *keys: RawCell, amount: RawCell = None, note: RawCell = None
) -> RawRow:
    cells: dict[str, RawCell] = {
        f"key{part}": value
        for part, value in enumerate(keys or (None,), start=1)
    }
    cells.update(amount=amount, note=note)
    return RawRow(number, cells)


def _table(
    profile: ProfileConfig, *rows: RawRow, source: DataSource = DataSource.OLD
) -> RawTable:
    config = profile.old if source is DataSource.OLD else profile.new
    columns = {field.id: i for i, field in enumerate(profile.fields, start=27)}
    return RawTable(
        source, config.sheet, columns, rows, path=f"{source.value}.xlsx"
    )


@pytest.mark.parametrize("sheet", ["архив", "Архив ", "Текущий"])
def test_sheet_name_must_match_exactly(sheet: str) -> None:
    profile = _profile()
    table = replace(_table(profile), sheet=sheet)

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.severity is DiagnosticSeverity.ERROR
    assert diagnostic.source is DataSource.OLD
    assert diagnostic.path == "old.xlsx"
    assert diagnostic.sheet == sheet
    assert profile.old.sheet in diagnostic.message


def test_source_must_match_expected_side() -> None:
    profile = _profile()
    table = replace(_table(profile), source=DataSource.NEW)

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.severity is DiagnosticSeverity.ERROR
    assert diagnostic.source is DataSource.NEW
    assert diagnostic.path == table.path
    assert diagnostic.sheet == table.sheet


@pytest.mark.parametrize(
    ("columns", "field_id", "column"),
    [
        ({"key1": 27, "note": 29}, "amount", None),
        ({"key1": 27, "amount": 28, "note": 29, "extra": 30}, "extra", 30),
    ],
)
def test_column_field_ids_must_match_profile_even_without_rows(
    columns: dict[str, int], field_id: str, column: int | None
) -> None:
    profile = _profile()
    table = replace(_table(profile), columns=columns)

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.field_id == field_id
    assert diagnostic.column == column
    assert diagnostic.row is None


@pytest.mark.parametrize(
    ("cells", "field_id", "column", "address"),
    [
        ({"key1": "X", "note": None}, "amount", 28, "AB7"),
        (
            {"key1": "X", "amount": None, "note": None, "extra": 0},
            "extra", None, None,
        ),
    ],
)
def test_row_field_ids_must_match_profile(
    cells: dict[str, RawCell],
    field_id: str,
    column: int | None,
    address: str | None,
) -> None:
    profile = _profile()
    table = _table(profile, RawRow(7, cells))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.severity is DiagnosticSeverity.ERROR
    assert diagnostic.source is DataSource.OLD
    assert diagnostic.path == "old.xlsx"
    assert diagnostic.sheet == "Архив"
    assert diagnostic.field_id == field_id
    assert diagnostic.row == 7
    assert diagnostic.column == column
    assert diagnostic.cell_address == address


@pytest.mark.parametrize("number", [True, False, 0, -1, 3.0, "3", None])
def test_rejects_invalid_column_numbers(number: object) -> None:
    profile = _profile()
    table = replace(
        _table(profile),
        columns={"key1": 27, "amount": cast(int, number), "note": 29},
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.field_id == "amount"
    assert diagnostic.cell_address is None
    assert repr(number) in diagnostic.message


@pytest.mark.parametrize("number", [True, False, 0, -1, 7.0, "7", None])
def test_rejects_invalid_row_numbers(number: object) -> None:
    profile = _profile()
    table = _table(profile, _row(cast(int, number), "X"))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.row is None
    assert diagnostic.cell_address is None
    assert repr(number) in diagnostic.message


@pytest.mark.parametrize("number", [1, 2, 13])
def test_rejects_rows_before_or_at_header_and_after_last_row(
    number: int,
) -> None:
    profile = _profile()
    table = _table(profile, _row(number))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.row == number


def test_rejects_reused_row_numbers_even_for_empty_rows() -> None:
    profile = _profile()
    table = _table(profile, _row(5, "X"), _row(5))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.row == 5


@pytest.mark.parametrize("source", list(DataSource))
def test_accepts_inclusive_last_row_and_first_row_after_header(
    source: DataSource,
) -> None:
    profile = _profile()
    first, last = (3, 12) if source is DataSource.OLD else (5, 10_000)
    table = _table(
        profile, _row(last, "last"), _row(first, "first"), source=source
    )

    outcome = compare._build_table_index(profile, table, source)

    assert outcome.diagnostics == ()
    assert outcome.non_empty_rows == 2
    assert outcome.records is not None
    assert {key: record.row for key, record in outcome.records.items()} == {
        ("last",): last,
        ("first",): first,
    }


def test_accepts_empty_range_when_last_row_equals_header() -> None:
    profile = replace(_profile(), old=TableConfig("Архив", 2, 2))
    table = _table(profile)

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.diagnostics == ()
    assert outcome.records == {}
    assert outcome.non_empty_rows == 0


def test_rejects_row_in_empty_range_even_if_all_cells_are_none() -> None:
    profile = replace(_profile(), old=TableConfig("Архив", 2, 2))
    table = _table(profile, _row(3))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.row == 3


def test_validates_all_rows_before_normalizing_any_cell() -> None:
    class UnreadableCells(dict[str, RawCell]):
        def __getitem__(self, key: str) -> RawCell:
            raise AssertionError("Нормализация началась до проверки структуры")

    profile = _profile()
    first = RawRow(5, UnreadableCells(_row(5, "X").cells))
    broken = RawRow(6, {"key1": "Y", "note": None})
    table = _table(profile, first, broken)

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.row == 6
    assert diagnostic.field_id == "amount"


@pytest.mark.parametrize("member", ["columns", "cells", "rows", "row"])
def test_rejects_wrong_structural_container_types(member: str) -> None:
    profile = _profile()
    table = _table(profile, _row(5, "X"))
    field_ids = ["key1", "amount", "note"]
    if member == "columns":
        table = replace(table, columns=cast(Mapping[str, int], field_ids))
    elif member == "cells":
        row = RawRow(5, cast(Mapping[str, RawCell], field_ids))
        table = replace(table, rows=(row,))
    elif member == "rows":
        table = replace(table, rows=cast(tuple[RawRow, ...], None))
    else:
        table = replace(table, rows=(cast(RawRow, None),))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows is None
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
    assert diagnostic.severity is DiagnosticSeverity.ERROR


def test_accumulates_structural_diagnostics_from_table_and_rows() -> None:
    profile = _profile()
    table = replace(
        _table(profile, RawRow(5, {"key1": "X", "amount": 1}), _row(13)),
        sheet="Другой лист",
        columns={"key1": True, "amount": 28, "note": 29},
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows is None
    assert all(
        d.code is DiagnosticCode.INVALID_TABLE_STRUCTURE
        and d.severity is DiagnosticSeverity.ERROR
        for d in outcome.diagnostics
    )
    locations = [
        (d.row, d.field_id, d.cell_address) for d in outcome.diagnostics
    ]
    assert locations == [
        (None, None, None),
        (None, "key1", None),
        (5, "note", "AC5"),
        (13, None, None),
    ]


def test_skips_rows_with_only_none_and_keeps_later_records() -> None:
    profile = _profile()
    table = _table(profile, _row(5), _row(6, "X"), _row(7), _row(8, "Y"))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.diagnostics == ()
    assert outcome.non_empty_rows == 2
    assert outcome.records == {
        ("X",): NormalizedRecord(
            ("X",), 6, {"key1": "X", "amount": None, "note": None}
        ),
        ("Y",): NormalizedRecord(
            ("Y",), 8, {"key1": "Y", "amount": None, "note": None}
        ),
    }


def test_skips_source_of_only_none_rows() -> None:
    profile = _profile()
    table = _table(profile, _row(5), _row(8))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.diagnostics == ()
    assert outcome.non_empty_rows == 0
    assert outcome.records == {}


@pytest.mark.parametrize(
    ("raw", "extra_code"),
    [
        ("", None),
        (" \t", None),
        (0, DiagnosticCode.INVALID_VALUE_TYPE),
        ("0", None),
        (False, DiagnosticCode.INVALID_VALUE_TYPE),
        (FormulaCell(None), DiagnosticCode.FORMULA_CACHE_MISSING),
        (ExcelCellError("#REF!"), DiagnosticCode.EXCEL_CELL_ERROR),
    ],
)
def test_non_none_content_counts_even_when_key_is_empty(
    raw: RawCell, extra_code: DiagnosticCode | None
) -> None:
    profile = _profile()
    table = _table(profile, _row(5), _row(6, note=raw))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.non_empty_rows == 1
    assert outcome.records is None
    key_error, *info_warnings = outcome.diagnostics
    assert key_error.code is DiagnosticCode.EMPTY_KEY
    assert key_error.severity is DiagnosticSeverity.ERROR
    assert key_error.row == 6
    if extra_code is None:
        assert info_warnings == []
    else:
        warning, = info_warnings
        assert warning.code is extra_code
        assert warning.severity is DiagnosticSeverity.WARNING


@pytest.mark.parametrize(
    ("kind", "raw", "normalized"),
    [
        (FieldType.TEXT, " 001Ab ", "001Ab"),
        (FieldType.NUMBER, 0, Decimal("0")),
        (FieldType.DATE, date(2026, 3, 4), date(2026, 3, 4)),
        (
            FieldType.DATE,
            datetime(2026, 3, 4, tzinfo=timezone(timedelta(hours=3))),
            date(2026, 3, 4),
        ),
    ],
)
def test_simple_key_is_tuple_of_normalized_type(
    kind: FieldType, raw: RawCell, normalized: KeyPart
) -> None:
    profile = _profile(kind)
    table = _table(profile, _row(5, raw))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.diagnostics == ()
    assert outcome.records is not None
    key, = outcome.records
    assert key == (normalized,)
    assert type(key[0]) is type(normalized)
    assert outcome.records[key].key == key


def test_index_preserves_decimal_key_precision_and_caller_context() -> None:
    profile = _profile(FieldType.NUMBER)
    first = Decimal("1.234567890123456789012345678901")
    second = Decimal("1.234567890123456789012345678902")
    table = _table(profile, _row(5, first), _row(6, second))

    with localcontext(prec=3, rounding=ROUND_DOWN, Emin=-9, Emax=9) as context:
        context.traps[FloatOperation] = True
        context.flags[DivisionByZero] = True
        before = repr(context)

        outcome = compare._build_table_index(profile, table, DataSource.OLD)

        assert getcontext() is context
        assert repr(context) == before

    assert outcome.diagnostics == ()
    assert outcome.non_empty_rows == 2
    assert outcome.records is not None
    assert set(outcome.records) == {(first,), (second,)}
    expected_by_row = {5: first, 6: second}
    for index_key, record in outcome.records.items():
        indexed_component, = index_key
        record_component, = record.key
        expected = expected_by_row[record.row].as_tuple()
        for component in (
            indexed_component, record_component, record.values["key1"]
        ):
            assert isinstance(component, Decimal)
            assert component.as_tuple() == expected


def test_composite_key_follows_profile_order_with_mixed_types() -> None:
    profile = _profile(FieldType.TEXT, FieldType.NUMBER, FieldType.DATE)
    first, second, third, amount, note = profile.fields
    profile = replace(profile, fields=(third, amount, first, note, second))
    row = _row(5, " 001Ab ", 2.5, datetime(2026, 3, 4), amount=7)
    table = replace(
        _table(profile, row),
        columns={"amount": 1, "key2": 2, "note": 3, "key1": 4, "key3": 5},
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    expected_key = (date(2026, 3, 4), "001Ab", Decimal("2.5"))
    assert outcome.diagnostics == ()
    assert outcome.records == {
        expected_key: NormalizedRecord(
            expected_key,
            5,
            {
                "key1": "001Ab",
                "key2": Decimal("2.5"),
                "key3": date(2026, 3, 4),
                "amount": Decimal(7),
                "note": None,
            },
        )
    }


@pytest.mark.parametrize(
    ("part", "code"),
    [
        (None, DiagnosticCode.EMPTY_KEY),
        ("2", DiagnosticCode.INVALID_VALUE_TYPE),
    ],
)
def test_invalid_key_component_prevents_key_even_with_valid_prefix(
    part: RawCell, code: DiagnosticCode
) -> None:
    profile = _profile(FieldType.TEXT, FieldType.NUMBER)
    table = _table(profile, _row(5, "X", part), _row(8, "X", part))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.non_empty_rows == 2
    assert outcome.records is None
    assert [(d.code, d.field_id, d.row) for d in outcome.diagnostics] == [
        (code, "key2", 5),
        (code, "key2", 8),
    ]


def test_distinct_composite_keys_preserve_case_zeros_and_separators() -> None:
    profile = _profile(FieldType.TEXT, FieldType.TEXT)
    table = _table(
        profile,
        _row(5, "A|B", "C"),
        _row(6, "A", "B|C"),
        _row(7, "001", "Ab"),
        _row(8, "001", "ab"),
        _row(9, "1", "Ab"),
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.diagnostics == ()
    assert outcome.records is not None
    assert set(outcome.records) == {
        ("A|B", "C"), ("A", "B|C"), ("001", "Ab"), ("001", "ab"), ("1", "Ab")
    }


@pytest.mark.parametrize("source", list(DataSource))
@pytest.mark.parametrize(
    ("kind", "raw_keys", "expected"),
    [
        (FieldType.TEXT, (" 001A ", "001A", "001A\t"), "001A"),
        (FieldType.NUMBER, (1, 1.0, Decimal("1.00")), Decimal("1")),
        (
            FieldType.DATE,
            (date(2026, 3, 4), datetime(2026, 3, 4), date(2026, 3, 4)),
            date(2026, 3, 4),
        ),
        pytest.param(
            FieldType.NUMBER,
            (0, -0.0, Decimal("0")),
            Decimal("0"),
            id="number-signed-zero",
        ),
    ],
)
def test_groups_equivalent_keys_and_sorts_row_numbers(
    source: DataSource,
    kind: FieldType,
    raw_keys: tuple[RawCell, ...],
    expected: KeyPart,
) -> None:
    profile = _profile(kind)
    rows = (_row(number, raw) for number, raw in zip((10, 5, 7), raw_keys))
    table = _table(profile, *rows, source=source)

    outcome = compare._build_table_index(profile, table, source)

    assert outcome.records is None
    assert outcome.non_empty_rows == 3
    diagnostic, = outcome.diagnostics
    assert diagnostic.code is DiagnosticCode.DUPLICATE_KEY
    assert diagnostic.severity is DiagnosticSeverity.ERROR
    assert diagnostic.normalized_key == (expected,)
    assert diagnostic.conflicting_rows == (5, 7, 10)
    assert diagnostic.source is source
    assert diagnostic.path == table.path
    assert diagnostic.sheet == table.sheet


def test_reports_separate_duplicate_groups_including_invalid_compare() -> None:
    profile = _profile(FieldType.TEXT, FieldType.NUMBER)
    table = _table(
        profile,
        _row(12, " A ", 1, amount="bad"),
        _row(11, "B", 2),
        _row(10, "A", 1.0),
        _row(8, "B ", Decimal("2.0")),
        _row(7, "A", Decimal("1"), amount=True),
        _row(5, "C", 1, amount=10),
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows == 6
    invalid = [
        (d.row, d.field_id, d.severity)
        for d in outcome.diagnostics
        if d.code is DiagnosticCode.INVALID_VALUE_TYPE
    ]
    assert invalid == [
        (12, "amount", DiagnosticSeverity.ERROR),
        (7, "amount", DiagnosticSeverity.ERROR),
    ]
    groups = [
        (d.normalized_key, d.conflicting_rows, d.severity)
        for d in outcome.diagnostics
        if d.code is DiagnosticCode.DUPLICATE_KEY
    ]
    assert len(outcome.diagnostics) == 4
    assert len(groups) == 2
    assert set(groups) == {
        (("A", Decimal(1)), (7, 10, 12), DiagnosticSeverity.ERROR),
        (("B", Decimal(2)), (8, 11), DiagnosticSeverity.ERROR),
    }


def test_same_key_in_different_sources_uses_independent_indexes() -> None:
    profile = _profile()
    old = _table(profile, _row(5, "X", amount=1))
    new = _table(profile, _row(6, "X", amount=2), source=DataSource.NEW)

    before = compare._build_table_index(profile, old, DataSource.OLD)
    after = compare._build_table_index(profile, new, DataSource.NEW)

    assert before.diagnostics == after.diagnostics == ()
    assert before.records is not None
    assert after.records is not None
    assert before.records[("X",)].values["amount"] == Decimal(1)
    assert after.records[("X",)].values["amount"] == Decimal(2)


def test_warnings_keep_valid_key_and_original_invalid_info() -> None:
    profile = _profile()
    raw_info = FormulaCell(None, "=A1")
    table = _table(
        profile, _row(5, FormulaCell(" 001 "), amount=0, note=raw_info)
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.non_empty_rows == 1
    cached, info = outcome.diagnostics
    assert cached.code is DiagnosticCode.FORMULA_CACHED_VALUE
    assert info.code is DiagnosticCode.FORMULA_CACHE_MISSING
    assert cached.severity is info.severity is DiagnosticSeverity.WARNING
    assert cached.field_id == "key1"
    assert info.field_id == "note"
    assert outcome.records is not None
    record = outcome.records[("001",)]
    assert record.values["amount"] == Decimal(0)
    invalid_info = record.values["note"]
    assert isinstance(invalid_info, InvalidInfo)
    assert invalid_info.raw is raw_info
    assert invalid_info == info.invalid_info


def test_accumulates_errors_and_warnings_from_other_fields_and_rows() -> None:
    profile = _profile()
    table = _table(
        profile,
        _row(5, None, amount="2", note=7),
        _row(6, "X", amount=FormulaCell("0")),
        _row(7, "Y", amount=2),
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.records is None
    assert outcome.non_empty_rows == 3
    invalid_type = DiagnosticCode.INVALID_VALUE_TYPE
    error = DiagnosticSeverity.ERROR
    warning = DiagnosticSeverity.WARNING
    assert [
        (d.row, d.field_id, d.code, d.severity) for d in outcome.diagnostics
    ] == [
        (5, "key1", DiagnosticCode.EMPTY_KEY, error),
        (5, "amount", invalid_type, error),
        (5, "note", invalid_type, warning),
        (6, "amount", DiagnosticCode.FORMULA_CACHED_VALUE, warning),
        (6, "amount", invalid_type, error),
    ]


def test_invalid_compare_preserves_key_without_creating_record() -> None:
    profile = _profile()
    row = _row(5, " X ", amount="bad")
    table = _table(profile, row)

    key, record, (diagnostic,) = compare._normalize_row(
        table, row, profile.fields
    )

    assert key == ("X",)
    assert record is None
    assert diagnostic.field_id == "amount"
    assert diagnostic.code is DiagnosticCode.INVALID_VALUE_TYPE
    assert diagnostic.severity is DiagnosticSeverity.ERROR


@pytest.mark.parametrize(
    ("rows", "expected_codes"),
    [
        ((_row(5, " X ", amount=5),), ()),
        (
            (_row(5, FormulaCell(" X "), note=1),),
            (
                DiagnosticCode.FORMULA_CACHED_VALUE,
                DiagnosticCode.INVALID_VALUE_TYPE,
            ),
        ),
        (
            (_row(5, " X ", amount="bad"),),
            (DiagnosticCode.INVALID_VALUE_TYPE,),
        ),
        (
            (RawRow(5, {"key1": " X ", "amount": None}),),
            (DiagnosticCode.INVALID_TABLE_STRUCTURE,),
        ),
        ((_row(5, " X "), _row(6, "X")), (DiagnosticCode.DUPLICATE_KEY,)),
    ],
)
def test_input_models_and_dictionaries_remain_unchanged(
    rows: tuple[RawRow, ...], expected_codes: tuple[DiagnosticCode, ...]
) -> None:
    profile = _profile()
    table = deepcopy(_table(profile, *rows))
    before = deepcopy((profile, table))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert tuple(d.code for d in outcome.diagnostics) == expected_codes
    assert (profile, table) == before


def test_index_and_record_values_reject_item_assignment() -> None:
    profile = _profile()
    table = _table(profile, _row(5, "X", amount=4))
    expected = NormalizedRecord(
        ("X",), 5, {"key1": "X", "amount": Decimal(4), "note": None}
    )

    outcome = compare._build_table_index(profile, table, DataSource.OLD)

    assert outcome.diagnostics == ()
    assert outcome.records is not None
    record = outcome.records[expected.key]

    index = cast(MutableMapping[Key, NormalizedRecord], outcome.records)
    with pytest.raises(TypeError):
        index[expected.key] = replace(expected, row=6)

    values = cast(
        MutableMapping[str, NormalizedValue | InvalidInfo], record.values
    )
    with pytest.raises(TypeError):
        values["amount"] = Decimal(8)

    assert outcome.records == {expected.key: expected}
    assert record == expected


def test_index_reads_mappings_and_owns_normalized_values() -> None:
    profile = _profile()
    cells: dict[str, RawCell] = {"key1": "X", "amount": 4, "note": None}
    table = _table(profile, RawRow(5, MappingProxyType(cells)))
    table = replace(table, columns=MappingProxyType(table.columns))

    outcome = compare._build_table_index(profile, table, DataSource.OLD)
    cells.update(key1="Y", amount=8)

    assert outcome.records is not None
    assert outcome.records == {
        ("X",): NormalizedRecord(
            ("X",), 5, {"key1": "X", "amount": Decimal(4), "note": None}
        )
    }


def test_preserves_unexpected_cell_mapping_failure() -> None:
    failure = ValueError("Ошибка реализации Mapping")

    class BrokenCells(dict[str, RawCell]):
        def __getitem__(self, key: str) -> RawCell:
            raise failure

    profile = _profile()
    row = RawRow(5, BrokenCells(_row(5, "X").cells))
    table = _table(profile, row)

    with pytest.raises(ValueError) as caught:
        compare._build_table_index(profile, table, DataSource.OLD)

    assert caught.value is failure
