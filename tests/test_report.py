"""Проверки повторно открытого XLSX через публичный API TableDiff."""

import json
import os
from contextlib import closing
from dataclasses import replace
from datetime import date
from decimal import Decimal
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile

import pytest
from openpyxl import load_workbook

import report
from cli_runner import command, run_cli
from compare import compare_tables
from config import load_profile, save_profile
from excel_io import read_table
from models import (
    ComparisonResult, DataSource, Diagnostic, DiagnosticCode as Code, DiagnosticSeverity,
    FieldRole, FieldType, FormulaCell, InvalidInfo, ProfileConfig, ReportContext,
)
from report import write_report

ROOT = Path(__file__).resolve().parents[1]
TITLES = ["Сводка", "Изменения", "Добавленные строки", "Удалённые строки", "Ошибки и предупреждения"]
HEADERS = ["Поле", "Старое значение", "Новое значение", "Разность", "Изменение, %"]
COUNTERS = ["Строк в старой таблице", "Строк в новой таблице", "Добавленные строки",
            "Удалённые строки", "Изменённые строки", "Неизменившиеся строки", "Изменения полей"]
CASES = json.loads((ROOT / "examples/expected/invalid.json").read_text())["cases"]


def comparison(context: ReportContext) -> tuple[ComparisonResult, ProfileConfig | None]:
    loaded = load_profile(context.profile_path)
    p = loaded.profile
    if not p:
        return ComparisonResult(None, loaded.diagnostics), None
    old = read_table(context.old_path, p, source=DataSource.OLD)
    new = read_table(context.new_path, p, source=DataSource.NEW)
    if old.table is None or new.table is None:
        return ComparisonResult(None, old.diagnostics + new.diagnostics), p
    return compare_tables(p, old.table, new.table), p


def context_for(name: str) -> ReportContext:
    data = ROOT / "examples/data"
    return ReportContext(data / f"{name}_old.xlsx", data / f"{name}_new.xlsx",
                         ROOT / "profiles" / f"{name}.json")


def saved(tmp_path: Path, context: ReportContext, cli_code: int | None = None) -> Path:
    path = tmp_path / "report.xlsx"
    if cli_code is not None:
        run_cli(command(context, path), cli_code)
        return path
    result, profile = comparison(context)
    assert write_report(result, context, path, profile=profile) == ()
    return path


def expected_value(value: object, kind: FieldType) -> object:
    if value is None:
        return None
    return date.fromisoformat(value) if kind == FieldType.DATE else value


@pytest.mark.parametrize("scenario", ["prices", "orders"])
@pytest.mark.parametrize("via_cli", [False, True], ids=["api", "cli"])
def test_reference(tmp_path: Path, scenario: str, via_cli: bool) -> None:
    ctx = context_for(scenario)
    p = load_profile(ctx.profile_path).profile
    assert p
    reference = json.loads((ROOT / "examples/expected" / f"{scenario}.json").read_text())
    keys = [f for f in p.fields if f.role == FieldRole.KEY]
    infos = [f for f in p.fields if f.role == FieldRole.INFO]
    fields = {f.id: f for f in p.fields}
    with closing(load_workbook(saved(tmp_path, ctx, 0 if via_cli else None))) as wb:
        assert wb.sheetnames == TITLES
        summary = dict(wb[TITLES[0]].values)
        assert summary["Статус"] == "Сверка выполнена"
        assert summary["Старый лист"] == p.old.sheet and summary["Новый лист"] == p.new.sheet
        assert summary["Старая книга"] == str(ctx.old_path) and summary["Профиль"] == str(ctx.profile_path)
        assert [summary[k] for k in COUNTERS] == [reference["summary"][k] for k in (
            "old_rows", "new_rows", "added", "removed", "changed", "unchanged", "field_changes")]
        changes = wb[TITLES[1]]
        assert [c.value for c in changes[1]] == [f.label for f in keys + infos] + HEADERS
        by_key = {(tuple(row[:len(keys)]), row[-5]): row for row in list(changes.values)[1:]}
        assert len(by_key) == changes.max_row - 1 == len(reference["changes"])
        for change in reference["changes"]:
            field = fields[change["field"]]
            row = by_key[tuple(change["key"]), field.label]
            assert row[len(keys):-5] == tuple(change["info"][f.id] for f in infos)
            for value, raw in zip(row[-4:-2], (change["before"], change["after"]), strict=True):
                expected = expected_value(raw, field.type)
                assert value == expected and type(value) == type(expected)
            assert row[-2] == change["delta"]
            pct = change["percent"]
            assert row[-1] == (None if pct is None else pytest.approx(pct))
        for row in list(changes.rows)[1:]:
            assert row[-1].number_format == "0.00%" and row[-1].data_type == "n"
        if scenario == "prices":
            rows = [row for row in list(changes.rows)[1:] if row[0].value == "00001"]
            assert len(rows) == 3 and all(row[0].data_type == "s" for row in rows)
            price, = (row for row in rows if row[-5].value == "Цена")
            assert [c.value for c in price[-4:]] == [500, 550, 50, 0.1]
        else:
            assert any(row[-4].data_type == "d" for row in list(changes.rows)[1:])
        for title, category in zip(TITLES[2:4], ("added", "removed"), strict=True):
            ws = wb[title]
            assert [c.value for c in ws[1]] == [f.label for f in p.fields]
            expected = {tuple(expected_value(record[f.id], f.type) for f in p.fields)
                        for record in reference[category]}
            actual = list(ws.values)[1:]
            assert len(actual) == len(expected) and set(actual) == expected
        assert wb[TITLES[-1]].max_row == 1
        assert all(ws.freeze_panes == "A2" and ws.auto_filter.ref for ws in wb)


@pytest.mark.parametrize("via_cli", [False, True], ids=["api", "cli"])
def test_missing_profile(tmp_path: Path, via_cli: bool) -> None:
    ctx = replace(context_for("prices"), profile_path=tmp_path / "missing.json")
    with closing(load_workbook(saved(tmp_path, ctx, 3 if via_cli else None))) as wb:
        assert wb.sheetnames == TITLES
        summary = dict(wb[TITLES[0]].values)
        assert summary["Статус"] == "Сверка не выполнена"
        assert all(summary[k] is None for k in COUNTERS)
        assert list(wb[TITLES[1]].values) == [("Ключ", *HEADERS)]
        for ws in wb.worksheets[2:4]:
            assert list(ws.values) == [("Ключ",)]
        assert wb[TITLES[-1]]["B2"].value == "profile_read_error"
        assert wb[TITLES[-1]]["E2"].value == str(ctx.profile_path)


@pytest.mark.parametrize("case", CASES, ids=[c["name"] for c in CASES])
@pytest.mark.parametrize("via_cli", [False, True], ids=["api", "cli"])
def test_blocked_report(tmp_path: Path, case: dict, via_cli: bool) -> None:
    name = case["scenario"]
    data = ROOT / "examples/data/invalid"
    ctx = ReportContext(data / f"{name}_valid.xlsx", data / (case["name"] + ".xlsx"),
                        ROOT / f"profiles/invalid_{name}.json")
    with closing(load_workbook(saved(tmp_path, ctx, 3 if via_cli else None))) as wb:
        summary = dict(wb[TITLES[0]].values)
        assert summary["Статус"] == "Сверка не выполнена" and all(summary[k] is None for k in COUNTERS)
        assert all(ws.max_row == 1 and ws.max_column > 1 for ws in wb.worksheets[1:4])
        header, detail = list(wb[TITLES[-1]].values)
        d = dict(zip(header, detail, strict=True))
        assert d["Код"] == ("invalid_value_type" if case["error"] == "invalid_type" else case["error"])
        assert d["Причина"] and d["Источник"] == "new" and d["Книга / путь"] == str(ctx.new_path)
        if case.get("key"):
            assert json.loads(d["Ключ"]) == case["key"]
            assert d["Конфликтующие строки"] == ", ".join(map(str, case["rows"]))
        elif case.get("missing_header"):
            assert d["Параметр профиля"] == "fields[1].new_column" and d["Ячейка"] is None
        else:
            assert d["Ячейка"] == case["input"]["cell"]


def test_text_warning_order_labels(tmp_path: Path) -> None:
    ctx = context_for("prices")
    result, p = comparison(ctx)
    raw = InvalidInfo(FormulaCell(None, "DO_NOT_EXECUTE()"), Code.FORMULA_CACHE_MISSING)
    warn = Diagnostic(DiagnosticSeverity.WARNING, raw.reason, "=literal", DataSource.NEW,
                      sheet="=sheet", row=4, column=3, cell_address="C4", field_id="name",
                      conflicting_columns=(2, 4), invalid_info=raw)
    changes = [replace(record, changes=record.changes[::-1], info={"name": raw, "brand": "#N/A"})
               for record in result.data.changed[::-1]]
    added = [replace(record, values={**record.values, "name": "", "brand": "=1+1"})
             for record in result.data.added[::-1]]
    modified = replace(result, diagnostics=(warn,), data=replace(result.data, changed=tuple(changes),
                       added=tuple(added), removed=result.data.removed[::-1]))
    updates = {"price": "Поле", "sku": "Дубль", "stock": "Дубль", "finish": "Дубль [sku]"}
    profile = replace(p, fields=tuple(replace(f, label=updates.get(f.id, f.label)) for f in p.fields))
    path = tmp_path / "warning.xlsx"
    assert write_report(modified, ctx, path, profile=profile) == ()
    with closing(load_workbook(path)) as wb:
        assert dict(wb[TITLES[0]].values)["Статус"] == "Сверка выполнена"
        ws = wb[TITLES[1]]
        assert ws["B2"].value == "[Недопустимое значение: formula_cache_missing]"
        assert ws["C2"].value == "#N/A" and ws["C2"].data_type == "s"
        expected = [(record.key[0], updates.get(change.field_id, change.field_id))
                    for record in sorted(changes, key=lambda r: r.new_row) for change in record.changes]
        assert [r[0] for r in list(ws.values)[1:]] == [k for k, _ in expected]
        sku_rows = [r for r in ws.values if r[0] == "00001"]
        assert [r[-5] for r in sku_rows] == ["Поле [price]", "Дубль [stock]", "Дубль [sku]"]
        ws = wb[TITLES[2]]
        headers = tuple(c.value for c in ws[1])
        assert len(set(headers)) == len(headers)
        assert ws["G2"].value == "" and ws["H2"].value == "=1+1" and ws["H2"].data_type == "s"
        assert [r[0] for r in list(ws.values)[1:]] == [r.key[0] for r in sorted(added, key=lambda r: r.row)]
        assert wb[TITLES[-1]]["C2"].value == "=literal"
        assert wb[TITLES[-1]]["N2"].value == "2, 4"
        assert all(c.data_type not in ("e", "f") for ws in wb for row in ws for c in row)


def blocked() -> ComparisonResult:
    return ComparisonResult(None, (Diagnostic(DiagnosticSeverity.ERROR, Code.PROFILE_READ_ERROR,
                                              "Профиль недоступен"),))


@pytest.mark.parametrize("source", ["old_path", "new_path", "profile_path"])
@pytest.mark.parametrize("alias", ["direct", "relative", "symbolic", "hard"])
def test_source_protection(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, source: str, alias: str) -> None:
    src = tmp_path / "input.xlsx"
    src.write_bytes(b"protected")
    ctx = replace(context_for("prices"), **{source: src})
    path = tmp_path / "report.xlsx"
    if alias == "direct":
        path = src
    elif alias == "relative":
        monkeypatch.chdir(tmp_path)
        path = Path("input.xlsx")
    elif alias == "symbolic":
        path.symlink_to(src)
    else:
        os.link(src, path)
    for overwrite in (False, True):
        detail, = write_report(blocked(), ctx, path, profile=None, overwrite=overwrite)
        assert detail.code == Code.REPORT_REPLACE_REFUSED and detail.path == str(path)
        assert path.read_bytes() == src.read_bytes() == b"protected"
        assert path.is_symlink() == (alias == "symbolic")


def test_safe_replace(tmp_path: Path) -> None:
    path = tmp_path / "report.xlsx"
    ctx = context_for("prices")
    assert write_report(blocked(), ctx, path, profile=None) == ()
    before = path.read_bytes()
    result, p = comparison(ctx)
    detail, = write_report(result, ctx, path, profile=p)
    assert detail.code == Code.REPORT_EXISTS and path.read_bytes() == before
    assert write_report(result, ctx, path, profile=p, overwrite=True) == ()
    with closing(load_workbook(path)) as wb:
        assert dict(wb.active.values)["Статус"] == "Сверка выполнена"


@pytest.mark.parametrize("overwrite", [False, True])
def test_concurrent_creation(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, overwrite: bool) -> None:
    path = tmp_path / "report.xlsx"
    link = os.link

    def concurrent(source: Path, target: Path) -> None:
        target.write_bytes(b"concurrent")
        link(source, target)

    monkeypatch.setattr(report.os, "link", concurrent)
    detail, = write_report(blocked(), context_for("prices"), path, profile=None, overwrite=overwrite)
    assert detail.code == Code.REPORT_EXISTS and path.read_bytes() == b"concurrent"
    assert list(tmp_path.iterdir()) == [path]


def test_changed_target(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = tmp_path / "report.xlsx"
    ctx = context_for("prices")
    assert write_report(blocked(), ctx, path, profile=None) == ()
    sync = os.fsync

    def change(fd: int) -> None:
        path.write_bytes(b"concurrent")
        sync(fd)

    monkeypatch.setattr(report.os, "fsync", change)
    detail, = write_report(blocked(), ctx, path, profile=None, overwrite=True)
    assert detail.code == Code.REPORT_TARGET_CHANGED and path.read_bytes() == b"concurrent"
    assert list(tmp_path.iterdir()) == [path]


@pytest.mark.parametrize("limit", ["rows", "columns", "long", "astral", "illegal", "unicode", "huge", "tiny"])
def test_limits_preserve_target(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, limit: str) -> None:
    ctx = context_for("prices")
    result, p = comparison(ctx)
    path = tmp_path / "report.xlsx"
    assert write_report(blocked(), ctx, path, profile=None) == ()
    before = path.read_bytes()
    if limit == "rows":
        monkeypatch.setattr(report, "MAX_ROWS", 10)
    elif limit == "columns":
        monkeypatch.setattr(report, "MAX_COLUMNS", 3)
    elif limit in ("huge", "tiny"):
        record = result.data.changed[0]
        change = replace(record.changes[0], delta=Decimal("1e500" if limit == "huge" else "1e-500"))
        result = replace(result, data=replace(result.data, changed=(replace(record, changes=(change,)),)))
    else:
        message = {"long": "a" * 32768, "astral": "😀" * 16384, "illegal": "ab\x00c",
                   "unicode": "bad\uffff"}[limit]
        result = replace(result, diagnostics=(replace(blocked().diagnostics[0], message=message),))
    errors = write_report(result, ctx, path, profile=p, overwrite=True)
    assert errors[0].code == (Code.REPORT_WRITE_ERROR if limit in ("illegal", "unicode")
                              else Code.REPORT_LIMIT_EXCEEDED)
    assert path.read_bytes() == before and list(tmp_path.iterdir()) == [path]


def test_cleanup_and_io_error(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = tmp_path / "report.xlsx"
    ctx = context_for("prices")

    def fail_sync(fd: int) -> None:
        raise OSError("test fsync")

    monkeypatch.setattr(report.os, "fsync", fail_sync)
    error, = write_report(blocked(), ctx, path, profile=None)
    assert error.code == Code.REPORT_WRITE_ERROR and error.path == str(path)
    assert "test fsync" in error.message and list(tmp_path.iterdir()) == []


def test_empty_success(tmp_path: Path) -> None:
    ctx = context_for("prices")
    result, p = comparison(ctx)
    data = result.data
    zero = replace(data.summary, old_rows=0, new_rows=0, added=0, removed=0, changed=0,
                   unchanged=0, field_changes=0)
    empty = ComparisonResult(replace(data, summary=zero, changed=(), added=(), removed=(), unchanged_keys=()))
    path = tmp_path / "empty.xlsx"
    assert write_report(empty, ctx, path, profile=p) == ()
    with closing(load_workbook(path)) as wb:
        summary = dict(wb.active.values)
        assert summary["Статус"] == "Сверка выполнена" and all(summary[k] == 0 for k in COUNTERS)
        assert all(ws.max_row == 1 for ws in wb.worksheets[1:])


def test_cleanup_warning(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = tmp_path / "report.xlsx"

    def fail_unlink(self: Path) -> None:
        raise PermissionError("test unlink")

    with monkeypatch.context() as patch:
        patch.setattr(Path, "unlink", fail_unlink)
        detail, = write_report(blocked(), context_for("prices"), path, profile=None)
    assert detail.severity == DiagnosticSeverity.WARNING and detail.code == Code.REPORT_CLEANUP_WARNING
    assert Path(detail.path).exists() and Path(detail.path).samefile(path)
    Path(detail.path).unlink()
    with closing(load_workbook(path)) as wb:
        assert wb.sheetnames == TITLES


@pytest.mark.parametrize("kind", ["dangling", "unrelated_link", "directory", "cycle"])
def test_nonregular_target(tmp_path: Path, kind: str) -> None:
    path = tmp_path / "report.xlsx"
    other = tmp_path / "unrelated.xlsx"
    if kind == "directory":
        path.mkdir()
    elif kind == "unrelated_link":
        other.write_bytes(b"preserve")
        path.symlink_to(other)
    elif kind == "cycle":
        path.symlink_to(path)
    else:
        path.symlink_to(other)
    d, = write_report(blocked(), context_for("prices"), path, profile=None, overwrite=True)
    assert d.code == Code.REPORT_REPLACE_REFUSED
    if kind == "unrelated_link":
        assert other.read_bytes() == b"preserve"
    if kind != "directory":
        assert path.is_symlink()


def test_failed_placement(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    path = tmp_path / "report.xlsx"
    ctx = context_for("prices")
    assert write_report(blocked(), ctx, path, profile=None) == ()
    before = path.read_bytes()

    def fail_replace(src: Path, dst: Path) -> None:
        raise OSError("test replace")

    monkeypatch.setattr(report.os, "replace", fail_replace)
    detail, = write_report(blocked(), ctx, path, profile=None, overwrite=True)
    assert detail.code == Code.REPORT_WRITE_ERROR and detail.path == str(path)
    assert path.read_bytes() == before and list(tmp_path.iterdir()) == [path]


@pytest.mark.parametrize("via_cli", [False, True], ids=["api", "cli"])
def test_warning_from_real_input(tmp_path: Path, via_cli: bool) -> None:
    from openpyxl import Workbook

    ctx = context_for("prices")
    p = load_profile(ctx.profile_path).profile
    p = replace(p, fields=tuple(f for f in p.fields if f.id in ("sku", "price", "name")))
    ctx = replace(ctx, old_path=tmp_path / "old.xlsx", new_path=tmp_path / "new.xlsx")
    for side, path in ((DataSource.OLD, ctx.old_path), (DataSource.NEW, ctx.new_path)):
        config = p.old if side == DataSource.OLD else p.new
        with closing(Workbook()) as wb:
            ws = wb.active
            ws.title = config.sheet
            for col, field in enumerate(p.fields, 1):
                ws.cell(config.header_row, col,
                        field.old_column if side == DataSource.OLD else field.new_column)
            ws.cell(config.header_row + 1, 1, "001")
            ws.cell(config.header_row + 1, 2, 20 if side == DataSource.NEW else 10)
            ws.cell(config.header_row + 1, 3, "=1+1" if side == DataSource.NEW else "valid")
            wb.save(path)
    path = tmp_path / "result.xlsx"
    if via_cli:
        ctx = replace(ctx, profile_path=tmp_path / "profile.json")
        assert save_profile(p, ctx.profile_path) == ()
        outcome = run_cli(command(ctx, path), 0)
        assert "formula_cache_missing" in outcome.stderr and "C4" in outcome.stderr
    else:
        first = read_table(ctx.old_path, p, source=DataSource.OLD)
        second = read_table(ctx.new_path, p, source=DataSource.NEW)
        assert first.table and second.table
        result = compare_tables(p, first.table, second.table)
        assert result.success and result.diagnostics
        assert write_report(result, ctx, path, profile=p) == ()
    with closing(load_workbook(path)) as wb:
        d, = list(wb[TITLES[-1]].values)[1:]
        assert d[:2] == ("warning", "formula_cache_missing") and d[8] == "C4"
        assert wb[TITLES[1]]["B2"].value == "[Недопустимое значение: formula_cache_missing]"
        assert all(c.data_type != "f" for ws in wb for row in ws for c in row)


def test_preserve_unrelated_workbook(tmp_path: Path) -> None:
    path = tmp_path / "input-copy.xlsx"
    path.write_bytes(context_for("prices").old_path.read_bytes())
    before = path.read_bytes()
    detail, = write_report(blocked(), context_for("prices"), path, profile=None, overwrite=True)
    assert detail.code == Code.REPORT_REPLACE_REFUSED and path.read_bytes() == before


@pytest.mark.parametrize("damage", ["plain_text", "truncated_zip", "missing_manifest",
                                    "malformed_workbook", "damaged_last_sheet", "bad_crc"])
def test_preserve_damaged_report(tmp_path: Path, damage: str) -> None:
    ctx = context_for("prices")
    original = saved(tmp_path, ctx)
    path = tmp_path / "damaged.xlsx"
    if damage == "plain_text":
        path.write_bytes(b"not an XLSX")
    elif damage == "truncated_zip":
        path.write_bytes(original.read_bytes()[:-32])
    else:
        with ZipFile(original) as source, ZipFile(path, "w") as output:
            for item in source.infolist():
                content = source.read(item)
                if damage == "missing_manifest" and item.filename == "[Content_Types].xml":
                    continue
                if damage == "malformed_workbook" and item.filename == "xl/workbook.xml":
                    content = b"<workbook"
                if damage == "damaged_last_sheet" and item.filename == "xl/worksheets/sheet5.xml":
                    content = content.removesuffix(b"</worksheet>")
                output.writestr(item, content)
            if damage == "bad_crc":
                output.writestr("media/blob.bin", b"CRC fixture 012345", compress_type=ZIP_STORED)
        if damage == "bad_crc":
            content = path.read_bytes()
            assert content.count(b"CRC fixture 012345") == 1
            path.write_bytes(content.replace(b"CRC fixture 012345", b"CRC fixture 012346"))
    before = path.read_bytes()
    detail, = write_report(blocked(), ctx, path, profile=None, overwrite=True)
    assert detail.code == Code.REPORT_REPLACE_REFUSED and detail.severity == DiagnosticSeverity.ERROR
    assert detail.path == str(path) and detail.message
    assert path.read_bytes() == before
    assert set(tmp_path.iterdir()) == {original, path}
