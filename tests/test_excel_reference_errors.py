import json
from pathlib import Path

import pytest

from compare import compare_tables
from config import load_profile
from excel_io import read_table
from models import DataSource, DiagnosticCode

ROOT = Path(__file__).resolve().parents[1]
CASES = json.loads((ROOT / "examples/expected/invalid.json").read_text())["cases"]


@pytest.mark.parametrize("case", CASES, ids=[case["name"] for case in CASES])
def test_excel_diagnostic(case: dict) -> None:
    scenario = case["scenario"]
    profile = load_profile(ROOT / "profiles" / f"invalid_{scenario}.json").profile
    assert profile
    directory = ROOT / "examples/data/invalid"
    path = directory / (case["name"] + ".xlsx")
    invalid = read_table(path, profile, source=DataSource.OLD)
    valid = read_table(directory / f"{scenario}_valid.xlsx", profile, source=DataSource.NEW)
    assert valid.table is not None and not valid.diagnostics
    if case["error"] == "missing_column":
        assert invalid.table is None
        diagnostic, = invalid.diagnostics
        assert diagnostic.code == DiagnosticCode.MISSING_COLUMN
        assert diagnostic.field_id == "price" and diagnostic.profile_parameter == "fields[1].old_column"
        assert diagnostic.column is diagnostic.cell_address is None
    else:
        assert invalid.table is not None and not invalid.diagnostics
        result = compare_tables(profile, invalid.table, valid.table)
        assert result.data is None
        diagnostic, = result.diagnostics
        code = "invalid_value_type" if case["error"] == "invalid_type" else case["error"]
        assert diagnostic.code.value == code
        if code == "duplicate_key":
            assert list(diagnostic.conflicting_rows) == case["rows"]
            assert list(diagnostic.normalized_key) == case["key"]
        else:
            assert diagnostic.cell_address == case["input"]["cell"]
    assert diagnostic.source is DataSource.OLD and diagnostic.path == str(path)
