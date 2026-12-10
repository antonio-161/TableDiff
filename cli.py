"""Командный интерфейс TableDiff для сверки двух книг XLSX."""

import argparse
import sys
from collections.abc import Sequence
from pathlib import Path

from models import ComparisonResult, DataSource, Diagnostic, DiagnosticSeverity, ReportContext


def _path(value: str) -> Path:
    if not value or "\0" in value:
        raise argparse.ArgumentTypeError("ожидается непустой путь без нулевого символа")
    return Path(value)


def _show(diagnostics: Sequence[Diagnostic]) -> None:
    for item in diagnostics:
        level = "Ошибка" if item.severity == DiagnosticSeverity.ERROR else "Предупреждение"
        location = [item.source.value if item.source else None, item.path, item.sheet,
                    item.cell_address, item.field_id, item.profile_parameter]
        if item.cell_address is None and item.row is not None:
            location.append(f"строка {item.row}")
        if item.normalized_key is not None:
            location.append(f"ключ {item.normalized_key!r}")
        for label, numbers in (("строки", item.conflicting_rows), ("столбцы", item.conflicting_columns)):
            if numbers:
                location.append(f"{label} {', '.join(map(str, numbers))}")
        where = ", ".join(part for part in location if part)
        suffix = f" ({where})" if where else ""
        print(f"{level} [{item.code.value}] {item.message}{suffix}", file=sys.stderr)


def _run(args: argparse.Namespace) -> int:
    # Загружать компоненты сверки только после разбора команды и --help.
    from compare import compare_tables
    from config import load_profile
    from excel_io import read_table
    from report import write_report

    loaded = load_profile(args.profile)
    profile = loaded.profile
    diagnostics = list(loaded.diagnostics)
    _show(loaded.diagnostics)
    data = None
    if profile is not None:
        old = read_table(args.old, profile, source=DataSource.OLD)
        _show(old.diagnostics)
        new = read_table(args.new, profile, source=DataSource.NEW)
        _show(new.diagnostics)
        diagnostics.extend(old.diagnostics)
        diagnostics.extend(new.diagnostics)
        if old.table is not None and new.table is not None:
            compared = compare_tables(profile, old.table, new.table, allow_empty_new=args.allow_empty_new)
            data = compared.data
            diagnostics.extend(compared.diagnostics)
            _show(compared.diagnostics)

    result = ComparisonResult(data, tuple(diagnostics))
    context = ReportContext(args.old, args.new, args.profile)
    saving = write_report(result, context, args.output, profile=profile, overwrite=args.overwrite)
    _show(saving)
    if any(item.severity == DiagnosticSeverity.ERROR for item in saving):
        return 4
    status = "Сверка выполнена" if result.success else "Сверка не выполнена"
    print(f"{status}. Отчёт сохранён: {args.output}")
    return 0 if result.success else 3


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m cli", allow_abbrev=False,
                                     description="Сверить две книги XLSX по JSON-профилю.")
    for flag, help_text in (("--old", "старая книга XLSX"), ("--new", "новая книга XLSX"),
                            ("--profile", "профиль JSON версии 1"), ("--output", "путь отчёта XLSX")):
        parser.add_argument(flag, required=True, type=_path, metavar="ПУТЬ", help=help_text)
    parser.add_argument("--allow-empty-new", action="store_true", help="разрешить пустую новую таблицу")
    parser.add_argument("--overwrite", action="store_true", help="разрешить замену существующего отчёта TableDiff")
    try:
        args = parser.parse_args(argv)
    except SystemExit as exc:
        return int(exc.code or 0)
    try:
        return _run(args)
    except Exception:
        # На границе процесса отделяем непредвиденный сбой от штатной диагностики.
        print("Внутренняя ошибка TableDiff. Не удалось завершить команду.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
