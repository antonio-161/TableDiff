"""Сверка результатов ядра с двумя штатными JSON-эталонами."""

import json
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import replace
from datetime import date
from decimal import Decimal
from itertools import combinations
from pathlib import Path
from typing import TypedDict

import pytest

from compare import compare_tables
from config import load_profile
from excel_io import read_table
from examples.generate_data import order_tables, price_tables
from models import (
    ChangedRecord,
    ComparisonData,
    DataSource,
    FieldConfig,
    FieldRole,
    FieldType,
    Key,
    KeyPart,
    NormalizedRecord,
    NormalizedValue,
    RawCell,
    RawRow,
    RawTable,
    TableConfig,
)


ROOT = Path(__file__).resolve().parents[1]

# Номера столбцов из раскладки business_book() с учётом полей вне профиля.
PRICE_OLD_COLUMNS = {
    "sku": 1, "price": 2, "stock": 3, "finish": 4,
    "available": 5, "reserve": 6, "name": 7, "brand": 8,
}
PRICE_NEW_COLUMNS = {
    "sku": 3, "price": 6, "stock": 2, "finish": 5,
    "available": 8, "reserve": 11, "name": 1, "brand": 9,
}
ORDER_OLD_COLUMNS = {
    "order_no": 1, "line_no": 2, "qty": 3, "due": 4,
    "status": 5, "buyer": 6, "warehouse": 7,
}
ORDER_NEW_COLUMNS = {
    "order_no": 2, "line_no": 5, "qty": 6, "due": 1,
    "status": 3, "buyer": 7, "warehouse": 4,
}

VALUE_TYPES = {
    FieldType.TEXT: str, FieldType.NUMBER: Decimal, FieldType.DATE: date,
}

type SourceRecords = Sequence[Mapping[str, RawCell]]
type SourceGenerator = Callable[[], Mapping[str, SourceRecords]]


class ReferenceChange(TypedDict):
    key: list[object]
    field: str
    before: object
    after: object
    delta: object
    percent: object
    info: dict[str, object]


def _raw_table(
    source: DataSource,
    config: TableConfig,
    columns: Mapping[str, int],
    fields: tuple[FieldConfig, ...],
    records: SourceRecords,
) -> RawTable:
    assert columns.keys() == {field.id for field in fields}, source
    assert config.header_row + len(records) == config.last_row, source
    rows = tuple(
        RawRow(number, {field.id: record[field.id] for field in fields})
        for number, record in enumerate(records, start=config.header_row + 1)
    )
    return RawTable(source, config.sheet, columns, rows)


def _reference_value(
    value: object, field_type: FieldType, context: str
) -> NormalizedValue:
    if value is None:
        return None
    if field_type is FieldType.NUMBER:
        assert type(value) is int or type(value) is Decimal, context
        return Decimal(value)
    assert isinstance(value, str), context
    return date.fromisoformat(value) if field_type is FieldType.DATE else value


def _reference_key(
    values: Iterable[object], key_fields: Sequence[FieldConfig], context: str
) -> Key:
    parts = tuple(values)
    assert len(parts) == len(key_fields), f"{context}, ключ {parts!r}"
    key: list[KeyPart] = []
    for value, field in zip(parts, key_fields):
        location = f"{context}, ключ {parts!r}, поле {field.id}"
        part = _reference_value(value, field.type, location)
        assert part is not None, location
        key.append(part)
    return tuple(key)


def _source_rows(
    records: SourceRecords,
    config: TableConfig,
    key_fields: Sequence[FieldConfig],
) -> dict[Key, int]:
    # Координаты берутся из исходного порядка, независимо от RawRow.number.
    rows: dict[Key, int] = {}
    for offset, record in enumerate(records, start=1):
        parts = (record[field.id] for field in key_fields)
        key = _reference_key(parts, key_fields, config.sheet)
        assert key not in rows, f"{config.sheet}, повтор ключа {key!r}"
        rows[key] = config.header_row + offset
    return rows


def _unique_keys(
    keys: Iterable[Key], key_fields: Sequence[FieldConfig], category: str
) -> set[Key]:
    seen: set[Key] = set()
    for key in keys:
        context = f"{category}, ключ {key!r}"
        assert type(key) is tuple and len(key) == len(key_fields), context
        for part, field in zip(key, key_fields):
            assert type(part) is VALUE_TYPES[field.type], (
                f"{context}, тип компонента {field.id}"
            )
        assert key not in seen, f"{context}, повтор ключа"
        seen.add(key)
    return seen


def _assert_exact(actual: object, expected: object, context: str) -> None:
    assert type(actual) is type(expected), (
        f"{context}, получен тип {type(actual).__name__}, "
        f"ожидался {type(expected).__name__}"
    )
    assert actual == expected, context


def _assert_values(
    actual: Mapping[str, object],
    expected: Mapping[str, object],
    fields: Sequence[FieldConfig],
    context: str,
) -> None:
    field_ids = {field.id for field in fields}
    assert actual.keys() == expected.keys() == field_ids, (
        f"{context}, состав полей"
    )
    for field in fields:
        location = f"{context}, поле {field.id}"
        value = _reference_value(expected[field.id], field.type, location)
        _assert_exact(actual[field.id], value, location)


def _assert_records(
    actual: Sequence[NormalizedRecord],
    expected: Sequence[Mapping[str, object]],
    source_rows: Mapping[Key, int],
    fields: Sequence[FieldConfig],
    key_fields: Sequence[FieldConfig],
    category: str,
) -> set[Key]:
    actual_keys = (record.key for record in actual)
    keys = _unique_keys(actual_keys, key_fields, category)
    reference: dict[Key, Mapping[str, object]] = {}
    for values in expected:
        parts = (values[field.id] for field in key_fields)
        key = _reference_key(parts, key_fields, category)
        assert key not in reference, (
            f"{category}, повтор ключа {key!r} в эталоне"
        )
        reference[key] = values
    assert keys == reference.keys(), category
    for record in actual:
        key = record.key
        context = f"{category}, ключ {key!r}"
        _assert_exact(record.row, source_rows[key], f"{context}, строка")
        _assert_values(record.values, reference[key], fields, context)
    return keys


def _assert_changed(
    actual: Sequence[ChangedRecord],
    expected: Sequence[ReferenceChange],
    old_rows: Mapping[Key, int],
    new_rows: Mapping[Key, int],
    fields: Sequence[FieldConfig],
    key_fields: Sequence[FieldConfig],
) -> set[Key]:
    actual_keys = (record.key for record in actual)
    keys = _unique_keys(actual_keys, key_fields, "changed")
    reference: dict[Key, dict[str, ReferenceChange]] = {}
    for item in expected:
        field_id = item["field"]
        key = _reference_key(item["key"], key_fields, f"changed, {field_id}")
        changes = reference.setdefault(key, {})
        location = f"changed {key!r}, поле {field_id}"
        assert field_id not in changes, f"{location}, повтор поля в эталоне"
        if changes:
            assert item["info"] == next(iter(changes.values()))["info"], (
                f"{location}, расходится info в эталоне"
            )
        changes[field_id] = item
    assert keys == reference.keys(), "changed"

    compare_types = {
        field.id: field.type
        for field in fields
        if field.role is FieldRole.COMPARE
    }
    info_fields = [field for field in fields if field.role is FieldRole.INFO]
    for record in actual:
        key = record.key
        context = f"changed, ключ {key!r}"
        _assert_exact(record.old_row, old_rows[key], f"{context}, строка OLD")
        _assert_exact(record.new_row, new_rows[key], f"{context}, строка NEW")
        changes = reference[key]
        field_ids: set[str] = set()
        for change in record.changes:
            field_id = change.field_id
            location = f"{context}, поле {field_id}"
            assert type(field_id) is str, location
            assert field_id not in field_ids, f"{location}, повтор поля"
            field_ids.add(field_id)
            assert field_id in changes, f"{location}, лишнее изменение"
            item = changes[field_id]
            field_type = compare_types[field_id]
            for name, actual_value, expected_value, value_type in (
                ("before", change.before, item["before"], field_type),
                ("after", change.after, item["after"], field_type),
                ("delta", change.delta, item["delta"], FieldType.NUMBER),
                ("percent", change.percent, item["percent"], FieldType.NUMBER),
            ):
                attribute = f"{location}, {name}"
                value = _reference_value(expected_value, value_type, attribute)
                _assert_exact(actual_value, value, attribute)
            _assert_values(record.info, item["info"], info_fields, location)
        assert field_ids == changes.keys(), (
            f"{context}, пропущены поля {changes.keys() - field_ids}"
        )
    return keys


def _assert_summary(
    data: ComparisonData,
    expected: Mapping[str, int],
    old_size: int,
    new_size: int,
) -> None:
    counts = {
        "old_rows": old_size,
        "new_rows": new_size,
        "added": len(data.added),
        "removed": len(data.removed),
        "changed": len(data.changed),
        "unchanged": len(data.unchanged_keys),
        "field_changes": sum(len(record.changes) for record in data.changed),
    }
    assert expected.keys() == counts.keys(), "summary, состав полей"
    for name, count in counts.items():
        actual = getattr(data.summary, name)
        _assert_exact(actual, expected[name], f"summary.{name}, эталон")
        _assert_exact(actual, count, f"summary.{name}, фактическое число")
    summary = data.summary
    common = summary.changed + summary.unchanged
    assert summary.old_rows == summary.removed + common, "summary, баланс OLD"
    assert summary.new_rows == summary.added + common, "summary, баланс NEW"


@pytest.mark.parametrize(
    ("scenario", "generate_records", "old_columns", "new_columns"),
    [
        pytest.param(
            "prices", price_tables, PRICE_OLD_COLUMNS, PRICE_NEW_COLUMNS,
            id="prices",
        ),
        pytest.param(
            "orders", order_tables, ORDER_OLD_COLUMNS, ORDER_NEW_COLUMNS,
            id="orders",
        ),
    ],
)
@pytest.mark.parametrize(
    ("reverse_old", "shift_new"),
    [
        pytest.param(False, False, id="original"),
        pytest.param(None, None, id="xlsx"),
        pytest.param(True, False, id="reverse-old"),
        pytest.param(False, True, id="shift-new"),
        pytest.param(True, True, id="reverse-old-shift-new"),
    ],
)
def test_comparison_matches_reference(
    scenario: str,
    generate_records: SourceGenerator,
    old_columns: Mapping[str, int],
    new_columns: Mapping[str, int],
    reverse_old: bool | None,
    shift_new: bool | None,
) -> None:
    loaded = load_profile(ROOT / "profiles" / f"{scenario}.json")
    assert loaded.success, loaded.diagnostics
    assert loaded.diagnostics == ()
    profile = loaded.profile
    assert profile is not None

    path = ROOT / "examples" / "expected" / f"{scenario}.json"
    with path.open(encoding="utf-8") as source:
        expected = json.load(source, parse_float=Decimal)
    assert expected["status"] == "success"

    records = generate_records()
    old_records = records["old"]
    new_records = records["new"]
    fields = profile.fields
    if reverse_old is None:
        tables = []
        for side, columns in ((DataSource.OLD, old_columns), (DataSource.NEW, new_columns)):
            filename = ROOT / "examples" / "data" / f"{scenario}_{side.value}.xlsx"
            reading = read_table(filename, profile, source=side)
            assert reading.table is not None, reading.diagnostics
            assert reading.diagnostics == () and reading.table.source == side
            assert reading.table.path == str(filename) and reading.table.columns == columns
            tables.append(reading.table)
        old, new = tables
    else:
        old = _raw_table(
            DataSource.OLD, profile.old, old_columns, fields, old_records
        )
        new = _raw_table(
            DataSource.NEW, profile.new, new_columns, fields, new_records
        )
    key_fields = [field for field in fields if field.role is FieldRole.KEY]
    old_rows = _source_rows(old_records, profile.old, key_fields)
    new_rows = _source_rows(new_records, profile.new, key_fields)

    if reverse_old:
        old = replace(old, rows=old.rows[::-1])
    if shift_new:
        new = replace(new, rows=new.rows[1:] + new.rows[:1])

    result = compare_tables(profile, old, new)
    assert result.success is True, result.diagnostics
    assert result.diagnostics == tuple(expected["diagnostics"])
    data = result.data
    assert data is not None

    added = _assert_records(
        data.added, expected["added"], new_rows, fields, key_fields, "added"
    )
    removed = _assert_records(
        data.removed, expected["removed"], old_rows, fields, key_fields,
        "removed",
    )
    changed = _assert_changed(
        data.changed, expected["changes"], old_rows, new_rows, fields,
        key_fields,
    )
    unchanged = _unique_keys(data.unchanged_keys, key_fields, "unchanged_keys")
    expected_unchanged = _unique_keys(
        (
            _reference_key(key, key_fields, "unchanged_keys")
            for key in expected["unchanged_keys"]
        ),
        key_fields,
        "эталон unchanged_keys",
    )
    assert unchanged == expected_unchanged, "unchanged_keys"
    categories = {
        "added": added, "removed": removed, "changed": changed,
        "unchanged_keys": unchanged,
    }
    for left, right in combinations(categories, 2):
        assert not categories[left] & categories[right], (
            f"пересечение {left} и {right}"
        )

    _assert_summary(
        data, expected["summary"], len(old_records), len(new_records)
    )
