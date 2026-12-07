from dataclasses import replace
from datetime import date, datetime
from decimal import localcontext

import pytest

from compare import compare_tables
from models import (
    DataSource, DiagnosticCode, ExcelDateValue, FieldConfig, FieldRole, FieldType, FormulaCell,
    ProfileConfig, RawRow, RawTable, TableConfig,
)


def test_date_invariants() -> None:
    with localcontext() as context:
        context.prec = 2
        value = ExcelDateValue("46000.000000001", "serial", "1900", date(2025, 12, 9), True)
    for changes in ({"has_nonzero_time": False}, {"has_nonzero_time": 1}, {"has_timezone": True},
                    {"date_system": "1904"}, {"calendar_date": date(2025, 12, 10)},
                    {"calendar_date": datetime(2025, 12, 9)}):
        with pytest.raises((ValueError, TypeError)):
            replace(value, **changes)
    assert ExcelDateValue("60", "serial", "1900", None, False).calendar_date is None
    iso = ExcelDateValue("2025-12-09T00:00:00.000000001Z", "iso", None, date(2025, 12, 9), True, True)
    with pytest.raises(ValueError):
        replace(iso, date_system="1904")


@pytest.mark.parametrize("formula", [False, True])
@pytest.mark.parametrize("role", list(FieldRole))
def test_invalid_calendar_day_by_role(role: FieldRole, formula: bool) -> None:
    field = FieldConfig("when", "Дата", "Дата", "Дата", role, FieldType.DATE)
    cfg = TableConfig("Лист", 1)
    fields = [field]
    if role != FieldRole.KEY:
        fields.insert(0, FieldConfig("id", "ID", "ID", "ID", FieldRole.KEY, FieldType.TEXT))
    profile = ProfileConfig(1, cfg, cfg, tuple(fields))
    invalid = ExcelDateValue("60", "serial", "1900", None, False)
    value = FormulaCell(invalid) if formula else invalid
    columns = {f.id: i for i, f in enumerate(fields, 1)}
    old = {"when": value}
    new = {"when": date(2025, 12, 9)}
    if role != FieldRole.KEY:
        old["id"] = new["id"] = "001"
    result = compare_tables(
        profile, RawTable(DataSource.OLD, "Лист", columns, (RawRow(2, old),)),
        RawTable(DataSource.NEW, "Лист", columns, (RawRow(2, new),)),
    )
    errors = [d for d in result.diagnostics if d.code == DiagnosticCode.INVALID_VALUE_TYPE]
    d, = errors
    assert d.field_id == "when" and d.row == 2 and d.source is DataSource.OLD
    assert result.success == (role == FieldRole.INFO)
    if role == FieldRole.INFO:
        assert d.invalid_info.raw is value
