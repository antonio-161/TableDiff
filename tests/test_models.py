from dataclasses import FrozenInstanceError
from decimal import Decimal

import pytest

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
