import os
import shutil
import subprocess
import sys
from contextlib import closing
from dataclasses import replace
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook

import cli
import config
import excel_io
from cli_runner import command, run_cli
from models import (
    DataSource, Diagnostic, DiagnosticCode, DiagnosticSeverity, ProfileConfig,
    ProfileLoadResult, ReportContext, TableReadResult,
)

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "examples/data"
PROFILE = ROOT / "profiles/invalid_prices.json"
VALID = DATA / "invalid/prices_valid.xlsx"


def mini(new: Path = VALID) -> ReportContext:
    return ReportContext(VALID, new, PROFILE)


def digest(path: Path) -> str:
    return sha256(path.read_bytes()).hexdigest()


def test_help_and_argument_errors(tmp_path: Path) -> None:
    target = tmp_path / "out.xlsx"
    ctx = mini()
    args = command(ctx, target)
    help_text = run_cli(["--help"], 0).stdout
    assert all(flag in help_text for flag in ("--old", "--new", "--profile", "--output",
                                              "--allow-empty-new", "--overwrite"))
    for invalid in ([], args[:-1], args + ["--over"], args + ["--overwrite=false"],
                    args[:-1] + [""], args + ["--unknown"]):
        assert run_cli(invalid, 2).stderr
    assert not target.exists()
    assert cli.main(["--help"]) == 0
    assert cli.main([]) == 2


def empty_book(path: Path) -> None:
    with closing(Workbook()) as wb:
        wb.active.title = "Мини-прайс"
        wb.active.append(["Артикул", "Цена", "Дата наличия"])
        wb.save(path)


@pytest.mark.parametrize("allow", [False, True])
def test_empty_new(tmp_path: Path, allow: bool) -> None:
    new = tmp_path / "empty.xlsx"
    empty_book(new)
    out = tmp_path / "report.xlsx"
    flags = ["--allow-empty-new"] if allow else []
    result = run_cli(command(mini(new), out, *flags), 0 if allow else 3)
    with closing(load_workbook(out)) as wb:
        summary = dict(wb.active.values)
        codes = [row[1] for row in list(wb.worksheets[-1].values)[1:]]
        assert all(code in result.stderr for code in codes)
        if allow:
            assert codes == ["empty_source"]
            assert summary["Статус"] == "Сверка выполнена" and summary["Строк в новой таблице"] == 0
            assert wb["Удалённые строки"].max_row - 1 == summary["Строк в старой таблице"] > 0
        else:
            assert "empty_new_not_allowed" in codes and summary["Статус"] == "Сверка не выполнена"
            assert summary["Удалённые строки"] is None


def test_both_read_failures_and_output_failure(tmp_path: Path) -> None:
    ctx = ReportContext(tmp_path / "old.xlsx", tmp_path / "new.xlsx", PROFILE)
    path = tmp_path / "diagnostic.xlsx"
    first = run_cli(command(ctx, path), 3)
    assert all(str(p) in first.stderr for p in (ctx.old_path, ctx.new_path))
    with closing(load_workbook(path)) as wb:
        assert [(row[1], row[3]) for row in list(wb.worksheets[-1].values)[1:]] == [
            ("workbook_read_error", "old"), ("workbook_read_error", "new")]
    before = digest(path)
    failed = run_cli(command(ctx, path), 4)
    assert failed.stderr.count("workbook_read_error") == 2 and "report_exists" in failed.stderr
    assert digest(path) == before
    missing = tmp_path / "missing" / "report.xlsx"
    assert "report_write_error" in run_cli(command(mini(), missing), 4).stderr
    assert not missing.exists()


@pytest.mark.parametrize("alias", ["old", "new", "profile", "symlink", "hardlink", "foreign"])
def test_protection(tmp_path: Path, alias: str) -> None:
    old, new, profile = (tmp_path / name for name in ("old.xlsx", "new.xlsx", "p.json"))
    for source, target in ((VALID, old), (VALID, new), (PROFILE, profile)):
        shutil.copyfile(source, target)
    ctx = ReportContext(old, new, profile)
    out = tmp_path / "report.xlsx"
    if alias in ("old", "new", "profile"):
        out = {"old": old, "new": new, "profile": profile}[alias]
    elif alias == "symlink":
        out.symlink_to(old)
    elif alias == "hardlink":
        os.link(new, out)
    else:
        shutil.copyfile(old, out)
    hashes = {p: digest(p) for p in (old, new, profile, out)}
    assert "report_replace_refused" in run_cli(command(ctx, out, "--overwrite"), 4).stderr
    assert all(digest(p) == sha for p, sha in hashes.items())
    assert out.is_symlink() == (alias == "symlink")


@pytest.mark.parametrize("scenario", ["prices", "orders"])
def test_reuse_profile_and_replace(tmp_path: Path, scenario: str) -> None:
    ctx = ReportContext(DATA / f"{scenario}_old.xlsx", DATA / f"{scenario}_new.xlsx",
                        ROOT / f"profiles/{scenario}.json")
    out = tmp_path / "отчёт с пробелами.xlsx"
    inputs = {p: digest(p) for p in (ctx.old_path, ctx.new_path, ctx.profile_path)}
    run_cli(command(ctx, out), 0)
    before = digest(out)
    assert "report_exists" in run_cli(command(ctx, out), 4).stderr
    assert digest(out) == before
    run_cli(command(ctx, out, "--overwrite"), 0)
    assert all(digest(p) == sha for p, sha in inputs.items())


def test_unexpected_error_at_process_boundary(tmp_path: Path) -> None:
    # Изолированный Python без site-packages: импорт рабочего компонента даёт исключение.
    base = [sys.executable, "-S", "-B", "-m", "cli"]
    env = {**os.environ, "PYTHONPATH": ""}
    out = tmp_path / "report.xlsx"
    result = subprocess.run([*base, *command(mini(), out)], cwd=ROOT, env=env,
                            capture_output=True, text=True, timeout=30)
    assert result.returncode == 1 and "Внутренняя ошибка" in result.stderr
    assert "Traceback" not in result.stderr and "ModuleNotFoundError" not in result.stderr
    assert not out.exists()
    help_result = subprocess.run([*base, "--help"], cwd=ROOT, env=env, capture_output=True,
                                 text=True, timeout=30)
    assert help_result.returncode == 0 and "--old" in help_result.stdout


@pytest.mark.parametrize("blocked", [False, True])
def test_cleanup_warning_after_publication(tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
                                           capsys: pytest.CaptureFixture[str], blocked: bool) -> None:
    unlink = Path.unlink

    def fail_cleanup(path: Path, missing_ok: bool = False) -> None:
        if path.parent == tmp_path and path.name.startswith(".tablediff-"):
            raise OSError("управляемый отказ очистки")
        unlink(path, missing_ok=missing_ok)

    out = tmp_path / "report.xlsx"
    ctx = mini(tmp_path / "missing.xlsx") if blocked else mini()
    monkeypatch.setattr(Path, "unlink", fail_cleanup)
    assert cli.main(command(ctx, out)) == (3 if blocked else 0)
    assert "report_cleanup_warning" in capsys.readouterr().err
    with closing(load_workbook(out)) as wb:
        assert dict(wb.active.values)["Статус"] == ("Сверка не выполнена" if blocked else "Сверка выполнена")


def test_merge_stage_warnings(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    load = config.load_profile
    read = excel_io.read_table
    warning = Diagnostic(DiagnosticSeverity.WARNING, DiagnosticCode.EMPTY_SOURCE, "контроль порядка")

    def load_with_warning(path: Path) -> ProfileLoadResult:
        return replace(load(path), diagnostics=(replace(warning, message="profile"),))

    def read_with_warning(path: Path, profile: ProfileConfig, *, source: DataSource) -> TableReadResult:
        return replace(read(path, profile, source=source), diagnostics=(replace(warning, message=source.value),))

    monkeypatch.setattr(config, "load_profile", load_with_warning)
    monkeypatch.setattr(excel_io, "read_table", read_with_warning)
    out = tmp_path / "report.xlsx"
    ctx = mini(DATA / "invalid/prices_duplicate.xlsx")
    assert cli.main(command(ctx, out)) == 3
    with closing(load_workbook(out)) as wb:
        rows = list(wb.worksheets[-1].values)[1:]
        assert [r[2] for r in rows[:3]] == ["profile", "old", "new"]
        assert rows[-1][1] == "duplicate_key"


def test_corrupt_input_xml(tmp_path: Path) -> None:
    damaged = tmp_path / "corrupt.xlsx"
    with ZipFile(VALID) as source, ZipFile(damaged, "w") as output:
        for item in source.infolist():
            data = b"<styleSheet" if item.filename == "xl/styles.xml" else source.read(item)
            output.writestr(item, data)
    out = tmp_path / "diagnostic.xlsx"
    before = digest(damaged)
    result = run_cli(command(mini(damaged), out), 3)
    assert "invalid_workbook" in result.stderr and before == digest(damaged)
    with closing(load_workbook(out)) as wb:
        assert wb.worksheets[-1]["B2"].value == "invalid_workbook"
