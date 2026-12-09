"""Создание отдельного отчёта TableDiff на основе результата сверки."""

import json
import math
import os
import stat
import sys
import zlib
from collections import Counter
from collections.abc import Iterable, Iterator, Sequence
from contextlib import closing
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import BinaryIO
from xml.parsers.expat import ExpatError, ParserCreate
from zipfile import BadZipFile, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import IllegalCharacterError, InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet

from models import (
    ComparisonResult, Diagnostic, DiagnosticCode as Code, DiagnosticSeverity,
    FieldConfig, FieldRole, InvalidInfo, NormalizedRecord, ProfileConfig, ReportContext,
)

SHEETS = ("Сводка", "Изменения", "Добавленные строки", "Удалённые строки",
          "Ошибки и предупреждения")
CHANGE_HEADERS = ("Поле", "Старое значение", "Новое значение", "Разность", "Изменение, %")
DIAGNOSTIC_HEADERS = (
    "Уровень", "Код", "Причина", "Источник", "Книга / путь", "Лист", "Строка",
    "Столбец", "Ячейка", "Поле", "Параметр профиля", "Ключ", "Конфликтующие строки",
    "Конфликтующие столбцы",
)
COUNTERS = (
    ("Строк в старой таблице", "old_rows"), ("Строк в новой таблице", "new_rows"),
    ("Добавленные строки", "added"), ("Удалённые строки", "removed"),
    ("Изменённые строки", "changed"), ("Неизменившиеся строки", "unchanged"),
    ("Изменения полей", "field_changes"),
)
MAX_ROWS = 1048576
MAX_COLUMNS = 16384
MAX_TEXT = 32767
type Value = str | int | Decimal | date | InvalidInfo | None


class ReportError(Exception):
    def __init__(self, code: Code, message: str) -> None:
        super().__init__(message)
        self.code = code


def _labels(fields: Sequence[FieldConfig]) -> dict[str, str]:
    counts = Counter(field.label.casefold() for field in fields)
    reserved = {name.casefold() for name in CHANGE_HEADERS}
    used = reserved | set(counts)
    labels = {}
    for field in fields:
        label = field.label
        if counts[label.casefold()] > 1 or label.casefold() in reserved:
            label = f"{label} [{field.id}]"
            while label.casefold() in used:
                label += f" [{field.id}]"
            used.add(label.casefold())
        labels[field.id] = label
    return labels


def _summary(result: ComparisonResult, context: ReportContext,
             profile: ProfileConfig | None) -> Iterator[Sequence[Value]]:
    yield "Показатель", "Значение"
    yield "Статус", "Сверка выполнена" if result.success else "Сверка не выполнена"
    yield "Старая книга", str(context.old_path)
    yield "Старый лист", profile.old.sheet if profile else None
    yield "Новая книга", str(context.new_path)
    yield "Новый лист", profile.new.sheet if profile else None
    yield "Профиль", str(context.profile_path) if context.profile_path else None
    for label, attribute in COUNTERS:
        yield label, getattr(result.data.summary, attribute) if result.data else None


def _diagnostics(result: ComparisonResult, context: ReportContext) -> Iterator[Sequence[Value]]:
    yield DIAGNOSTIC_HEADERS
    for d in result.diagnostics:
        source = d.source.value if d.source else None
        path = d.path
        if path is None and source:
            path = str(context.old_path if source == "old" else context.new_path)
        key = (json.dumps([str(part) for part in d.normalized_key], ensure_ascii=False)
               if d.normalized_key is not None else None)
        yield (d.severity.value, d.code.value, d.message, source, path, d.sheet, d.row,
               d.column, d.cell_address, d.field_id, d.profile_parameter, key,
               ", ".join(map(str, d.conflicting_rows)) or None,
               ", ".join(map(str, d.conflicting_columns)) or None)


def _records(records: Sequence[NormalizedRecord], fields: Sequence[FieldConfig],
             labels: dict[str, str]) -> Iterator[Sequence[Value]]:
    yield [labels[f.id] for f in fields] or ["Ключ"]
    for record in sorted(records, key=lambda record: record.row):
        yield [record.values[f.id] for f in fields]


def _changes(result: ComparisonResult, keys: Sequence[FieldConfig], info: Sequence[FieldConfig],
             labels: dict[str, str], positions: dict[str, int]) -> Iterator[Sequence[Value]]:
    headers = [labels[f.id] for f in (*keys, *info)] or ["Ключ"]
    yield (*headers, *CHANGE_HEADERS)
    if result.data:
        for record in sorted(result.data.changed, key=lambda record: record.new_row):
            prefix = (*record.key, *(record.info[f.id] for f in info))
            for change in sorted(record.changes, key=lambda item: positions[item.field_id]):
                yield (*prefix, labels[change.field_id], change.before, change.after,
                       change.delta, change.percent)


def _check_size(title: str, row_count: int, column_count: int) -> None:
    if row_count > MAX_ROWS or column_count > MAX_COLUMNS:
        raise ReportError(Code.REPORT_LIMIT_EXCEEDED,
                          f"Лист «{title}»: {row_count} строк, {column_count} столбцов; "
                          f"предел {MAX_ROWS} × {MAX_COLUMNS}.")


def _sheet(ws: Worksheet, rows: Iterable[Sequence[Value]], *, percent: bool = False) -> None:
    widths: dict[int, int] = {}
    for index, values in enumerate(rows, 1):
        for column, value in enumerate(values, 1):
            cell = ws.cell(index, column)
            if isinstance(value, InvalidInfo):
                value = f"[Недопустимое значение: {value.reason.value}]"
            if isinstance(value, str):
                if len(value.encode("utf-16-le")) // 2 > MAX_TEXT:
                    raise ReportError(Code.REPORT_LIMIT_EXCEEDED,
                                      f"{ws.title}!{cell.coordinate}: превышен лимит длины текста.")
                if "\ufffe" in value or "\uffff" in value:
                    raise ReportError(Code.REPORT_WRITE_ERROR,
                                      f"{ws.title}!{cell.coordinate}: символ недопустим в XML.")
                # Простой пустой str openpyxl читает как None. Пустой текстовый узел сохраняет "".
                cell.value = value if value else CellRichText([""])
                cell.data_type = "s"
            else:
                if isinstance(value, Decimal):
                    binary = float(value) if value.is_finite() else math.inf
                    if (not math.isfinite(float("%.16g" % binary))
                            or (value and abs(binary) < sys.float_info.min)):
                        raise ReportError(Code.REPORT_LIMIT_EXCEEDED,
                                          f"{ws.title}!{cell.coordinate}: число вне диапазона Excel.")
                cell.value = value
            if isinstance(value, date):
                cell.number_format = "yyyy-mm-dd"
            if index == 1:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="28536B")
                cell.alignment = Alignment(vertical="center")
            elif percent and column == len(values):
                cell.number_format = "0.00%"
            widths[column] = max(widths.get(column, 10), min(64, len(str(value or "")) + 2))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column, width in widths.items():
        ws.column_dimensions[get_column_letter(column)].width = width


def _fill(wb: Workbook, result: ComparisonResult, context: ReportContext,
          profile: ProfileConfig | None) -> None:
    if result.success and profile is None:
        raise ValueError("Для успешного результата нужен профиль.")
    fields = profile.fields if profile else ()
    labels = _labels(fields)
    keys = [f for f in fields if f.role == FieldRole.KEY]
    compared = [f for f in fields if f.role == FieldRole.COMPARE]
    info = [f for f in fields if f.role == FieldRole.INFO]
    positions = {field.id: index for index, field in enumerate(fields)}
    data = result.data
    _check_size(SHEETS[0], 7 + len(COUNTERS), 2)
    _check_size(SHEETS[1], 1 + (sum(len(r.changes) for r in data.changed) if data else 0),
                max(1, len(keys) + len(info)) + len(CHANGE_HEADERS))
    _check_size(SHEETS[2], 1 + (len(data.added) if data else 0), max(1, len(fields)))
    _check_size(SHEETS[3], 1 + (len(data.removed) if data else 0), max(1, len(fields)))
    _check_size(SHEETS[4], 1 + len(result.diagnostics), len(DIAGNOSTIC_HEADERS))
    worksheet = wb.active
    worksheet.title = SHEETS[0]
    _sheet(worksheet, _summary(result, context, profile))
    _sheet(wb.create_sheet(SHEETS[1]), _changes(result, keys, info, labels, positions), percent=True)
    for name, records in ((SHEETS[2], result.data.added if result.data else ()),
                          (SHEETS[3], result.data.removed if result.data else ())):
        _sheet(wb.create_sheet(name), _records(records, (*keys, *compared, *info), labels))
    _sheet(wb.create_sheet(SHEETS[4]), _diagnostics(result, context))


def _destination(path: Path, context: ReportContext) -> os.stat_result | None:
    try:
        info = path.lstat()
    except FileNotFoundError:
        info = None
    for source in (context.old_path, context.new_path, context.profile_path):
        if source is None:
            continue
        try:
            same_path = source.resolve() == path.resolve()
        except RuntimeError as exc:
            raise ReportError(Code.REPORT_REPLACE_REFUSED, f"Не удалось разрешить путь: {exc}") from exc
        if same_path:
            raise ReportError(Code.REPORT_REPLACE_REFUSED, f"Цель совпадает с входным файлом {source}.")
        if info is not None:
            try:
                original = source.stat()
            except FileNotFoundError:
                continue
            if os.path.samestat(info, original):
                raise ReportError(Code.REPORT_REPLACE_REFUSED, f"Цель ссылается на входной файл {source}.")
    if info is not None and (not stat.S_ISREG(info.st_mode) or info.st_nlink != 1):
        raise ReportError(Code.REPORT_REPLACE_REFUSED, "Цель должна быть обычным файлом с одной ссылкой.")
    return info


def _signature(info: os.stat_result | None) -> tuple[int, ...] | None:
    if info is None:
        return None
    return (info.st_dev, info.st_ino, info.st_nlink, info.st_mode, info.st_size,
            info.st_mtime_ns, info.st_ctime_ns)


def _check_package(stream: BinaryIO) -> None:
    # Потоковое открытие книги читает лишь часть XML. Перед заменой дочитываем все части.
    with ZipFile(stream) as archive:
        for part in archive.infolist():
            with archive.open(part) as member:
                if part.filename.lower().endswith((".xml", ".rels")):
                    try:
                        ParserCreate(namespace_separator=" ").ParseFile(member)
                    except ExpatError as exc:
                        raise ReportError(Code.REPORT_REPLACE_REFUSED,
                                          f"Повреждён XML в {part.filename}: {exc}") from exc
                else:
                    while member.read(1024 * 1024):
                        pass  # Полное чтение проверяет CRC бинарной части.


def _check_existing_report(path: Path, expected: os.stat_result) -> None:
    """Подтвердить назначение открытой цели до разрешённой замены."""
    def open_regular(name: str, flags: int) -> int:
        return os.open(name, flags | os.O_NOFOLLOW | os.O_NONBLOCK)

    try:
        with open(path, "rb", opener=open_regular) as stream:
            if _signature(os.fstat(stream.fileno())) != _signature(expected):
                raise ReportError(Code.REPORT_TARGET_CHANGED, "Цель подменена перед открытием.")
            _check_package(stream)
            stream.seek(0)
            with closing(load_workbook(stream, read_only=True, data_only=False, keep_links=False)) as old:
                if tuple(old.sheetnames) == SHEETS and len(old.worksheets) == len(SHEETS):
                    first = old[SHEETS[0]].iter_rows(min_row=1, max_row=1, max_col=2, values_only=True)
                    with closing(first):
                        if next(first, ()) == ("Показатель", "Значение"):
                            return
    except (BadZipFile, zlib.error, EOFError, SyntaxError, InvalidFileException,
            KeyError, IndexError, ValueError) as exc:
        raise ReportError(Code.REPORT_REPLACE_REFUSED, f"Цель не распознана как отчёт: {exc}") from exc
    raise ReportError(Code.REPORT_REPLACE_REFUSED, "В существующей книге отсутствует структура отчёта TableDiff.")


def write_report(result: ComparisonResult, context: ReportContext, path: Path, *,
                 profile: ProfileConfig | None, overwrite: bool = False) -> tuple[Diagnostic, ...]:
    """Возвращает диагностику сохранения; диагностика сверки остаётся внутри отчёта."""
    if (not isinstance(result, ComparisonResult) or not isinstance(context, ReportContext)
            or not isinstance(path, Path) or type(overwrite) is not bool
            or (profile is not None and not isinstance(profile, ProfileConfig))):
        raise TypeError("Некорректные аргументы write_report.")
    temporary = None
    diagnostics = []
    try:
        expected = _destination(path, context)
        if expected is not None and not overwrite:
            raise ReportError(Code.REPORT_EXISTS, "Отчёт уже существует.")
        if expected is not None:
            _check_existing_report(path, expected)
        with closing(Workbook(iso_dates=True)) as wb:
            _fill(wb, result, context, profile)
            with NamedTemporaryFile(dir=path.parent, prefix=".tablediff-", suffix=".tmp",
                                    delete=False) as stream:
                temporary = Path(stream.name)
                wb.save(stream)
                stream.flush()
                os.fsync(stream.fileno())
        if expected is None:
            try:
                os.link(temporary, path)
            except FileExistsError as exc:
                raise ReportError(Code.REPORT_EXISTS, "Цель появилась во время записи.") from exc
        else:
            if _signature(_destination(path, context)) != _signature(expected):
                raise ReportError(Code.REPORT_TARGET_CHANGED, "Цель изменилась во время записи.")
            os.replace(temporary, path)
            temporary = None
    except ReportError as exc:
        diagnostics.append(Diagnostic(DiagnosticSeverity.ERROR, exc.code, str(exc), path=str(path)))
    except (OSError, UnicodeError, IllegalCharacterError) as exc:
        diagnostics.append(Diagnostic(DiagnosticSeverity.ERROR, Code.REPORT_WRITE_ERROR, str(exc), path=str(path)))
    finally:
        if temporary is not None:
            try:
                temporary.unlink()
            except OSError as exc:
                diagnostics.append(Diagnostic(DiagnosticSeverity.WARNING, Code.REPORT_CLEANUP_WARNING,
                                              f"Не удалось удалить временный файл: {exc}", path=str(temporary)))
    return tuple(diagnostics)
