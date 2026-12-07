from datetime import date, time, timedelta
from pathlib import Path
from typing import Any

import pytest

import excel_io
from examples.stage3_books import generate
from models import (
    DataSource, DiagnosticCode as Code, ExcelCellError, ExcelDateValue, FieldConfig,
    FieldRole, FieldType, FormulaCell, ProfileConfig, TableConfig, TableReadResult,
)


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> Path:
    path = tmp_path_factory.mktemp("reader")
    generate(path)
    return path


def read(path: Path, *names: str, sheet: str = "Data", last: int | None = None,
         header: int = 2, side: DataSource = DataSource.OLD) -> TableReadResult:
    cfg = TableConfig(sheet, header, last)
    fields = tuple(FieldConfig(f"f{i}", name, name, name, FieldRole.KEY, FieldType.TEXT)
                   for i, name in enumerate(names))
    profile = ProfileConfig(1, cfg, cfg, fields)
    return excel_io.read_table(path, profile, source=side)


@pytest.mark.parametrize("side", list(DataSource))
def test_headers(books: Path, side: DataSource) -> None:
    path = books / "headers.xlsx"
    result = read(path, "ID", "#N/A", "ID", side=side)
    assert result.table.columns == {"f0": 1, "f1": 8, "f2": 1}
    bad = read(path, "dup", "dup", "42", "True", "Cache", "id", " ID", side=side)
    assert bad.table is None
    for i, diagnostic in enumerate(bad.diagnostics):
        assert diagnostic.field_id == f"f{i}"
        assert diagnostic.profile_parameter == f"fields[{i}].{side.value}_column"
        assert diagnostic.source == side and diagnostic.path == str(path)
        assert diagnostic.row == 2 and diagnostic.cell_address is diagnostic.column is None
    assert [d.code for d in bad.diagnostics] == [Code.AMBIGUOUS_COLUMN]*2 + [Code.MISSING_COLUMN]*5
    assert [d.conflicting_columns for d in bad.diagnostics[:2]] == [(2, 4)]*2
    for title in (" Data", "data", "Data ", "Missing", "Diagram"):
        d, = read(path, "ID", sheet=title, side=side).diagnostics
        assert d.sheet == title and d.profile_parameter == side.value + ".sheet"
        assert d.code == (Code.UNSUPPORTED_SHEET_TYPE if title == "Diagram" else Code.MISSING_SHEET)
    for name in ("header", "last"):
        d, = read(path, "ID", **{name: 1048577}, side=side).diagnostics
        assert d.code == Code.INVALID_TABLE_RANGE
        assert d.profile_parameter == f"{side.value}.{name}_row"


@pytest.mark.parametrize("variant", ["absent", "short", "narrow", "large", "exact"])
def test_boundaries(books: Path, variant: str) -> None:
    path = books / f"layout_{variant}.xlsx"
    for last, expected in ((1000, [3, 1000]), (None, [3, 1000, 1100]), (2, [])):
        result = read(path, "ID", sheet="Layout", last=last)
        assert result.table is not None, result.diagnostics
        assert [r.number for r in result.table.rows] == expected
    assert read(path, "ID", sheet="Empty").diagnostics[0].code == Code.MISSING_COLUMN


def test_raw_values(books: Path) -> None:
    rows = read(books / "values.xlsx", "ID", "Value").table.rows
    expected = [None, None, "", "  ", 0, "0", False, -3, 1.25, ExcelCellError("#N/A"), "#N/A",
                ExcelDateValue("46000", "serial", "1900", date(2025, 12, 9), False),
                time(12), timedelta(hours=36), "00001", 1]
    for number, (r, value) in enumerate(zip(rows, expected, strict=True), 3):
        assert r.number == number and r.cells["f0"] == str(number)
        assert r.cells["f1"] == value and type(r.cells["f1"]) is type(value)


def test_caches(books: Path) -> None:
    result = read(books / "formula_cache.xlsx", "Value", "Other")
    assert result.table, result.diagnostics
    rows = result.table.rows
    assert rows[0].cells["f1"] == FormulaCell("", '""')
    values = [None, None, None, 3, "ok", True,
              ExcelDateValue("46000.000000001", "serial", "1900", date(2025, 12, 9), True),
              ExcelCellError("#N/A"), 11, 12]
    for r, expected in zip(rows, values, strict=True):
        assert isinstance(r.cells["f0"], FormulaCell)
        value = r.cells["f0"].cached
        assert value == expected and type(value) is type(expected)
    assert rows[-1].cells["f0"].expression is None


@pytest.mark.parametrize("kind", ["array", "dataTable"])
def test_area(books: Path, kind: str) -> None:
    for start, fields, field in [(1, ["Value"], None), (3, ["ID"], "f0"),
                                 (3, ["Value"], "f0"), (3, ["Value", "Value"], None),
                                 (20, ["Value"], "f0")]:
        d, = read(books / f"{kind}_{start}.xlsx", *fields).diagnostics
        assert (d.code, d.row, d.column, d.cell_address, d.field_id) == (
            Code.UNSUPPORTED_FORMULA_TYPE, start, 1, f"A{start}", field)
    assert read(books / f"{kind}_20.xlsx", "Value", last=19).table.rows == ()


@pytest.mark.parametrize("system", ["1900", "1904"])
def test_dates(books: Path, system: str) -> None:
    result = read(books / f"dates_{system}.xlsx", "Value")
    assert result.table, result.diagnostics
    values = [r.cells["f0"] for r in result.table.rows]
    typical = date(2025, 12, 9) if system == "1900" else date(2029, 12, 10)
    early = ([None, date(1900, 2, 28), None, date(1900, 3, 1)] if system == "1900"
             else [date(1904, 1, 1), date(1904, 2, 29), date(1904, 3, 1), date(1904, 3, 2)])
    calendars = [typical, *early, None, date.max, None, typical, typical, *[date(2025, 12, 9)]*3]
    for number, (value, day) in enumerate(zip(values[:-2], calendars, strict=True), 3):
        assert value.calendar_date == day
        assert value.has_nonzero_time == (number in (11, 12, 13))
        assert value.has_timezone == (number in (14, 15))
        assert value.date_system == (system if number <= 12 else None)
    assert values[-2:] == [time(12), timedelta(hours=60)]


def test_package(books: Path) -> None:
    for i in (0, 1):
        assert read(books / f"package_{i}.xlsx", "Value").table.columns == {"f0": 2}
    for pair in ("00", "01", "10", "11"):
        assert read(books / f"coords_{pair}.xlsx", "One", header=1).table.rows == ()
    for name in ("bad_zip", "bad_workbook", "bad_iso", "missing_part", "broken_link"):
        assert read(books / f"{name}.xlsx", "Value").diagnostics[0].code == Code.INVALID_WORKBOOK
    iso, = read(books / "bad_iso.xlsx", "Value").diagnostics
    assert (iso.cell_address, iso.row, iso.column, iso.field_id) == ("B3", 3, 2, "f0")
    for last in (2, 3):
        assert read(books / "late_xml.xlsx", "ID", last=last).diagnostics[0].code == Code.INVALID_WORKBOOK
    assert read(books / "wrong.xls", "ID").diagnostics[0].code == Code.UNSUPPORTED_WORKBOOK_FORMAT


def test_source_failure(tmp_path: Path) -> None:
    path = tmp_path / "missing.xlsx"
    for _ in range(2):
        d, = read(path, "ID").diagnostics
        assert d.code == Code.WORKBOOK_READ_ERROR and d.path == str(path)
        path.mkdir(exist_ok=True)


def test_changed(books: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = tmp_path / "changed.xlsx"
    path.write_bytes((books / "headers.xlsx").read_bytes())
    fstat = excel_io.os.fstat

    def mutate(fd: int) -> Any:
        stat = fstat(fd)
        with path.open("ab") as stream:
            stream.write(b"x")
        return stat

    monkeypatch.setattr(excel_io.os, "fstat", mutate)
    assert read(path, "ID").diagnostics[0].code == Code.WORKBOOK_CHANGED_DURING_READ


@pytest.mark.parametrize("name", ["ID", "Missing", "unexpected"])
@pytest.mark.parametrize("operation", ["unlink", "close"])
def test_cleanup(books: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
                 name: str, operation: str) -> None:
    factory = excel_io.NamedTemporaryFile

    def fail(*args: Any, **kwargs: Any) -> None:
        raise OSError("тест очистки")

    def temporary(**kwargs: Any) -> Any:
        output = factory(dir=tmp_path, **kwargs)
        if operation == "close":
            close = output.close

            def failed_close() -> None:
                close()
                fail()

            output.close = failed_close
        return output

    monkeypatch.setattr(excel_io, "NamedTemporaryFile", temporary)
    if operation == "unlink":
        monkeypatch.setattr(Path, "unlink", fail)
    if name == "unexpected":
        def unexpected(*args: Any) -> None:
            raise RuntimeError("тест чтения")
        monkeypatch.setattr(excel_io, "read_rows", unexpected)
        with pytest.raises(RuntimeError, match="тест чтения") as error:
            read(books / "headers.xlsx", "ID")
        assert "тест очистки" in error.value.__notes__[0]
    else:
        result = read(books / "headers.xlsx", name)
        expected = [Code.MISSING_COLUMN] if name == "Missing" else []
        assert result.table is None
        assert [d.code for d in result.diagnostics] == [*expected, Code.WORKBOOK_READ_ERROR]
        assert result.diagnostics[-1].path == str(books / "headers.xlsx")


def test_permission_error(books: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = books / "headers.xlsx"
    original = Path.open

    def inaccessible(self: Path, *args: Any, **kwargs: Any) -> Any:
        if self == path:
            raise PermissionError("тест доступа")
        return original(self, *args, **kwargs)

    monkeypatch.setattr(Path, "open", inaccessible)
    detail, = read(path, "ID").diagnostics
    assert detail.code == Code.WORKBOOK_READ_ERROR and "тест доступа" in detail.message


def test_alternative_cache(books: Path) -> None:
    result = read(books / "alternative.xlsx", "Value", last=3)
    d, = result.diagnostics
    assert result.table is None and d.code == Code.UNSUPPORTED_FORMULA_TYPE
    assert d.cell_address == "B3" and d.field_id == "f0"


def test_no_leaked_descriptors(books: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    descriptors = Path("/proc/self/fd")
    factory = excel_io.NamedTemporaryFile
    monkeypatch.setattr(excel_io, "NamedTemporaryFile", lambda **kw: factory(dir=tmp_path, **kw))
    before = set(descriptors.iterdir())
    for name in ("ID", "Missing"):
        for _ in range(4):
            read(books / "headers.xlsx", name, last=2)
    assert set(descriptors.iterdir()) == before
    assert not tuple(tmp_path.iterdir())


@pytest.mark.parametrize("error", [RuntimeError, ValueError, KeyError])
def test_programming_exception(books: Path, monkeypatch: pytest.MonkeyPatch,
                               error: type[Exception]) -> None:
    def fail(*args: Any) -> None:
        raise error("внутренняя ошибка")

    monkeypatch.setattr(excel_io, "map_headers", fail)
    with pytest.raises(error, match="внутренняя ошибка"):
        read(books / "headers.xlsx", "ID")


@pytest.mark.parametrize(("fmt", "expected"), [
    ("YYYY-MM-DD", date(1900, 1, 2)), ("mmm", date(1900, 1, 2)),
    ('hh:mm "days"', time(12)), ("[Red]hh:mm", time(12)),
])
def test_number_format_tokens(tmp_path: Path, fmt: str, expected: date | time) -> None:
    from openpyxl import Workbook

    path = tmp_path / "format.xlsx"
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Data"
    sheet["A2"] = "Value"
    sheet["A3"] = 2.5
    sheet["A3"].number_format = fmt
    wb.save(path)
    wb.close()
    value = read(path, "Value").table.rows[0].cells["f0"]
    if isinstance(expected, date):
        assert value.calendar_date == expected and value.has_nonzero_time
    else:
        assert value == expected and type(value) is time
