"""Проверка диагностик ядра по штатному эталону без чтения Excel."""

import json
from collections.abc import Mapping, Sequence
from copy import deepcopy
from datetime import date
from pathlib import Path
from typing import NotRequired, TypedDict

import pytest

from compare import compare_tables
from config import load_profile
from models import (
    DataSource,
    DiagnosticCode,
    DiagnosticSeverity,
    RawCell,
    RawRow,
    RawTable,
    TableConfig,
)


ROOT = Path(__file__).resolve().parents[1]
PRICE_DATE = date(2026, 12, 1)
BASE_PRICE = {"sku": "00001", "price": 500, "available": PRICE_DATE}
BASE_ORDER = {"order_no": "Z-2601", "line_no": "01", "qty": 3}
OLD_RECORDS = {
    "prices": (BASE_PRICE,),
    "orders": (BASE_ORDER, {**BASE_ORDER, "line_no": "02", "qty": 4}),
}
COLUMNS = {
    "prices": {"sku": 1, "price": 2, "available": 3},
    "orders": {"order_no": 1, "line_no": 2, "qty": 3},
}
# Исходные значения из invalid_books(), заданные независимо от JSON.
NEW_RECORDS = {
    "prices_duplicate": (
        BASE_PRICE, {"sku": "00001", "price": 550, "available": None},
    ),
    "prices_duplicate_trimmed": (
        BASE_PRICE, {"sku": " 00001 ", "price": 550, "available": None},
    ),
    "prices_empty_key": ({**BASE_PRICE, "sku": None},),
    "prices_text_number": ({**BASE_PRICE, "price": "500"},),
    "prices_text_date": ({**BASE_PRICE, "available": "2026-12-01"},),
    "prices_numeric_key": ({**BASE_PRICE, "sku": 1},),
    "orders_duplicate": (BASE_ORDER, {**BASE_ORDER, "qty": 4}),
    "orders_empty_component": (
        BASE_ORDER, {**BASE_ORDER, "line_no": None, "qty": 4},
    ),
}
CORE_CODES = {
    "duplicate_key": DiagnosticCode.DUPLICATE_KEY,
    "empty_key": DiagnosticCode.EMPTY_KEY,
    # Строковое значение DiagnosticCode в ядре — invalid_value_type.
    "invalid_type": DiagnosticCode.INVALID_VALUE_TYPE,
}
# Отсутствующий заголовок выявляется при чтении Excel на этапе 3.
EXCEL_CASE = "prices_missing_column"


class ReferenceCell(TypedDict):
    cell: str
    cell_type: str
    value: str | int | None


class ReferenceCase(TypedDict):
    name: str
    scenario: str
    error: str
    input: ReferenceCell
    key: NotRequired[list[str]]
    rows: NotRequired[list[int]]


@pytest.fixture(scope="module")
def reference_cases() -> dict[str, ReferenceCase]:
    path = ROOT / "examples" / "expected" / "invalid.json"
    with path.open(encoding="utf-8") as source:
        reference = json.load(source)
    assert reference["status"] == "failed"
    assert reference["summary"] is None
    cases: dict[str, ReferenceCase] = {}
    for case in reference["cases"]:
        name = case["name"]
        assert name not in cases, f"Повтор сценария {name} в эталоне"
        cases[name] = case
    assert cases.keys() == NEW_RECORDS.keys() | {EXCEL_CASE}
    assert cases[EXCEL_CASE]["error"] == "missing_column"
    return cases


def _table(
    source: DataSource,
    config: TableConfig,
    columns: Mapping[str, int],
    records: Sequence[Mapping[str, RawCell]],
    name: str,
) -> RawTable:
    rows = tuple(
        RawRow(number, dict(record))
        for number, record in enumerate(records, start=config.header_row + 1)
    )
    if config.last_row is not None:
        assert rows[-1].number == config.last_row
    return RawTable(source, config.sheet, dict(columns), rows, f"{name}.xlsx")


def _check_reference_input(
    table: RawTable, expected: ReferenceCell
) -> tuple[int, int, str]:
    # В мини-таблицах используются только однобуквенные столбцы A–C.
    address = expected["cell"]
    assert address[0] in "ABC", address
    column = "ABC".index(address[0]) + 1
    number = int(address[1:])
    row, = (row for row in table.rows if row.number == number)
    field_id, = (
        field for field, index in table.columns.items() if index == column
    )
    value = row.cells[field_id]
    assert type(value) is type(expected["value"]), address
    assert value == expected["value"], address
    if value is None:
        # Пустая ячейка эталона с меткой n передаётся ядру как None.
        assert expected["value"] is None and expected["cell_type"] == "n"
    else:
        assert type(value) is {"s": str, "n": int}[expected["cell_type"]]
    return number, column, field_id


@pytest.mark.parametrize("name", NEW_RECORDS)
def test_blocking_diagnostic_matches_reference(
    name: str, reference_cases: Mapping[str, ReferenceCase]
) -> None:
    scenario = name.split("_", maxsplit=1)[0]
    case = reference_cases[name]
    assert case["scenario"] == scenario
    loaded = load_profile(ROOT / "profiles" / f"invalid_{scenario}.json")
    assert loaded.success, loaded.diagnostics
    assert loaded.diagnostics == ()
    profile = loaded.profile
    assert profile is not None

    columns = COLUMNS[scenario]
    old_name = f"{scenario}_valid"
    old = _table(
        DataSource.OLD, profile.old, columns, OLD_RECORDS[scenario], old_name
    )
    new = _table(DataSource.NEW, profile.new, columns, NEW_RECORDS[name], name)
    row, column, field_id = _check_reference_input(new, case["input"])
    saved = deepcopy((old, new))

    result = compare_tables(profile, old, new)

    assert (old, new) == saved
    for table, original in zip((old, new), saved):
        for current_row, original_row in zip(table.rows, original.rows):
            for field, value in original_row.cells.items():
                assert type(current_row.cells[field]) is type(value)
    assert result.success is False, result
    assert result.data is None
    assert len(result.diagnostics) == 1, result.diagnostics
    diagnostic, = result.diagnostics
    code = CORE_CODES[case["error"]]
    assert diagnostic.code is code
    assert diagnostic.severity is DiagnosticSeverity.ERROR
    assert diagnostic.source is DataSource.NEW
    assert diagnostic.sheet == profile.new.sheet
    assert diagnostic.path == f"{name}.xlsx"

    if code is DiagnosticCode.DUPLICATE_KEY:
        assert "key" in case and "rows" in case
        assert diagnostic.normalized_key == tuple(case["key"])
        assert diagnostic.conflicting_rows == tuple(sorted(case["rows"]))
        assert diagnostic.row is None
        assert diagnostic.column is None
        assert diagnostic.cell_address is None
        assert diagnostic.field_id is None
    else:
        assert diagnostic.row == row
        assert diagnostic.column == column
        assert diagnostic.cell_address == case["input"]["cell"]
        assert diagnostic.field_id == field_id
