from collections.abc import Mapping
from dataclasses import FrozenInstanceError, fields
from decimal import Decimal
from types import MappingProxyType
from typing import get_type_hints

import pytest

import models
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
    ProfileConfig,
    ProfileLoadResult,
    TableConfig,
)


def test_profile_models_are_frozen_and_use_approved_defaults() -> None:
    table = TableConfig("Лист", 1)
    field = FieldConfig(
        "sku", "Артикул", "Код", "SKU", FieldRole.KEY, FieldType.TEXT
    )
    profile = ProfileConfig(1, table, table, (field,))
    result = ProfileLoadResult(profile)

    assert table.last_row is None
    assert field.percent is False
    assert result.success is True
    assert result.diagnostics == ()
    assert ProfileLoadResult(None).success is False
    for model, attribute in (
        (table, "sheet"),
        (field, "id"),
        (profile, "version"),
        (result, "profile"),
    ):
        with pytest.raises(FrozenInstanceError):
            setattr(model, attribute, None)


def test_diagnostic_can_carry_approved_context_and_raw_values() -> None:
    basic = Diagnostic(
        DiagnosticSeverity.ERROR, DiagnosticCode.INVALID_PROFILE, "Ошибка"
    )
    assert basic.severity.value == "error"
    assert basic.code.value == "invalid_profile"
    assert basic.source is None
    assert basic.path is None
    assert basic.sheet is None
    assert basic.row is None
    assert basic.column is None
    assert basic.cell_address is None
    assert basic.field_id is None
    assert basic.profile_parameter is None
    assert basic.normalized_key is None
    assert basic.conflicting_rows == ()
    assert basic.invalid_info is None

    error = ExcelCellError("#DIV/0!")
    formula = FormulaCell(error)
    assert formula.cached is error
    assert formula.expression is None
    info = InvalidInfo(formula, DiagnosticCode.EXCEL_CELL_ERROR)
    diagnostic = Diagnostic(
        DiagnosticSeverity.WARNING,
        DiagnosticCode.EXCEL_CELL_ERROR,
        "Ошибка Excel",
        source=DataSource.NEW,
        path="new.xlsx",
        sheet="Лист",
        row=2,
        column=3,
        cell_address="C2",
        field_id="sale",
        normalized_key=("sku", Decimal("1")),
        conflicting_rows=(2, 3),
        invalid_info=info,
    )
    assert diagnostic.source.value == "new"
    assert diagnostic.invalid_info is info
    assert diagnostic.invalid_info.raw is formula
    assert diagnostic.invalid_info.reason.value == "excel_cell_error"
    with pytest.raises(FrozenInstanceError):
        setattr(diagnostic, "row", 3)


def test_comparison_models_are_frozen_and_preserve_input() -> None:
    cells: dict[str, models.RawCell] = {"sku": " 001 ", "price": None}
    columns = {"sku": 1, "price": 3}
    row = models.RawRow(4, cells)
    table = models.RawTable(DataSource.OLD, "Прайс", columns, (row,))
    values: dict[str, models.NormalizedValue | InvalidInfo] = {
        "sku": "001",
        "price": None,
    }
    record = models.NormalizedRecord(("001",), 4, values)

    assert table.path is None
    assert table.columns == {"sku": 1, "price": 3}
    assert table.rows == (row,)
    assert row.number == record.row == 4
    assert row.cells == {"sku": " 001 ", "price": None}
    assert record.key == ("001",)
    assert record.values == {"sku": "001", "price": None}

    for model, attribute in (
        (row, "cells"),
        (table, "columns"),
        (record, "values"),
    ):
        with pytest.raises(FrozenInstanceError):
            setattr(model, attribute, {})


def test_comparison_models_use_approved_fields_and_annotations() -> None:
    contracts = (
        (
            models.FieldChange,
            {
                "field_id": str,
                "before": models.NormalizedValue,
                "after": models.NormalizedValue,
                "delta": Decimal | None,
                "percent": Decimal | None,
            },
        ),
        (
            models.ChangedRecord,
            {
                "key": models.Key,
                "old_row": int,
                "new_row": int,
                "changes": tuple[models.FieldChange, ...],
                "info": Mapping[str, models.NormalizedValue | InvalidInfo],
            },
        ),
        (
            models.ComparisonSummary,
            {
                "old_rows": int,
                "new_rows": int,
                "added": int,
                "removed": int,
                "changed": int,
                "unchanged": int,
                "field_changes": int,
            },
        ),
        (
            models.ComparisonData,
            {
                "summary": models.ComparisonSummary,
                "added": tuple[models.NormalizedRecord, ...],
                "removed": tuple[models.NormalizedRecord, ...],
                "changed": tuple[models.ChangedRecord, ...],
                "unchanged_keys": tuple[models.Key, ...],
            },
        ),
        (
            models.ComparisonResult,
            {
                "data": models.ComparisonData | None,
                "diagnostics": tuple[Diagnostic, ...],
            },
        ),
    )

    for model, annotations in contracts:
        assert tuple(field.name for field in fields(model)) == tuple(
            annotations
        )
        assert get_type_hints(model) == annotations


def test_successful_comparison_result_keeps_data_and_warnings() -> None:
    numeric = models.FieldChange(
        "price", Decimal("10"), Decimal("12"), Decimal("2"), Decimal("0.2")
    )
    text = models.FieldChange("status", None, "Передан")
    invalid = InvalidInfo(False, DiagnosticCode.INVALID_VALUE_TYPE)
    info: Mapping[str, models.NormalizedValue | InvalidInfo] = (
        MappingProxyType({"name": invalid, "note": "В наличии"})
    )
    changed = models.ChangedRecord(("001",), 2, 5, (numeric, text), info)
    added = models.NormalizedRecord(("002",), 6, {"price": Decimal("20")})
    removed = models.NormalizedRecord(("003",), 3, {"price": Decimal("30")})
    summary = models.ComparisonSummary(3, 3, 1, 1, 1, 1, 2)
    data = models.ComparisonData(
        summary, (added,), (removed,), (changed,), (("004",),)
    )
    warning = Diagnostic(
        DiagnosticSeverity.WARNING,
        DiagnosticCode.INVALID_VALUE_TYPE,
        "Неверное информационное значение.",
        invalid_info=invalid,
    )
    result = models.ComparisonResult(data, (warning,))

    assert result.success is True
    assert result.diagnostics == (warning,)
    assert models.ComparisonResult(data).diagnostics == ()
    assert result.data is data
    assert data.summary is summary
    assert data.added == (added,)
    assert data.removed == (removed,)
    assert data.changed == (changed,)
    assert data.unchanged_keys == (("004",),)
    assert changed.key == ("001",)
    assert (changed.old_row, changed.new_row) == (2, 5)
    assert changed.changes == (numeric, text)
    assert changed.info == {"name": invalid, "note": "В наличии"}
    assert numeric.field_id == "price"
    assert (numeric.before, numeric.after) == (Decimal("10"), Decimal("12"))
    assert (numeric.delta, numeric.percent) == (Decimal("2"), Decimal("0.2"))
    assert text.delta is None
    assert text.percent is None
    for model, attribute in (
        (numeric, "before"),
        (changed, "info"),
        (summary, "field_changes"),
        (data, "summary"),
        (result, "data"),
    ):
        with pytest.raises(FrozenInstanceError):
            setattr(model, attribute, None)


def test_failed_comparison_result_keeps_blocking_diagnostic() -> None:
    error = Diagnostic(
        DiagnosticSeverity.ERROR,
        DiagnosticCode.NUMERIC_CALCULATION_ERROR,
        "Ошибка расчёта разности.",
    )
    result = models.ComparisonResult(None, (error,))

    assert result.success is False
    assert result.data is None
    assert result.diagnostics == (error,)
