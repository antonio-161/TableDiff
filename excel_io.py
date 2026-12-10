"""Чтение исходной книги XLSX по проверенному профилю."""

import os
import posixpath
import re
from collections.abc import Callable, Generator, Iterator
from contextlib import ExitStack, contextmanager
from dataclasses import dataclass, field
from datetime import datetime, time, timedelta
from pathlib import Path
from tempfile import NamedTemporaryFile
from types import MappingProxyType
from typing import Any, Protocol
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.styles.numbers import is_datetime, is_timedelta_format
from openpyxl.utils.datetime import from_ISO8601
from openpyxl.utils.exceptions import CellCoordinatesException
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries

from models import (
    DataSource, Diagnostic, DiagnosticCode as Code, DiagnosticSeverity, ExcelCellError,
    ExcelDateValue, FormulaCell, ProfileConfig, RawCell, RawRow, RawTable, TableConfig,
    TableReadResult, excel_date_parts, has_row_content,
)

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
BOOK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
MAX_ROW = 1048576
MAX_COL = 16384


class InvalidPackage(ValueError):
    """Подтверждённый дефект входных данных."""


@contextmanager
def decoding(label: str) -> Iterator[None]:
    try:
        yield
    except (ValueError, KeyError, IndexError, OverflowError, CellCoordinatesException) as exc:
        raise InvalidPackage(f"{label}: {exc}") from exc


class ReadFailure(Exception):
    def __init__(self, *diagnostics: Diagnostic) -> None:
        super().__init__(diagnostics[0].message)
        self.diagnostics = diagnostics


class Closable(Protocol):
    def close(self) -> None: ...


@dataclass
class Request:
    path: Path
    profile: ProfileConfig
    source: DataSource
    config: TableConfig
    sheet: str | None = None
    cleanup_errors: list[Diagnostic] = field(default_factory=list)

    def cleanup(self, action: Callable[[], None], label: str) -> None:
        try:
            action()
        except OSError as exc:
            self.cleanup_errors.append(self.diagnostic(Code.WORKBOOK_READ_ERROR, f"Очистка {label}: {exc}"))

    @contextmanager
    def managed[T: Closable](self, resource: T, label: str) -> Iterator[T]:
        try:
            yield resource
        finally:
            self.cleanup(resource.close, label)

    def diagnostic(self, code: Code, message: str, **context: Any) -> Diagnostic:
        return Diagnostic(DiagnosticSeverity.ERROR, code, message, source=self.source,
                          path=str(self.path), sheet=self.sheet, **context)

    def failure(self, code: Code, message: str, **context: Any) -> ReadFailure:
        return ReadFailure(self.diagnostic(code, message, **context))


def snapshot(request: Request, output: Any) -> None:
    with request.managed(request.path.open("rb"), str(request.path)) as source:
        before = os.fstat(source.fileno())
        total = 0
        while block := source.read(1024 * 1024):
            total += output.write(block)
        after = os.fstat(source.fileno())
        attributes = ("st_dev", "st_ino", "st_size", "st_mtime_ns", "st_ctime_ns")
        changed = [key for key in attributes if getattr(before, key) != getattr(after, key)]
        if total != before.st_size or changed:
            raise request.failure(Code.WORKBOOK_CHANGED_DURING_READ,
                                  f"Источник изменился при копировании: {changed}, байт {total}")
    output.flush()
    output.seek(0)


def link(z: ZipFile, owner: str, *, identity: str | None = None) -> tuple[str, str]:
    folder, filename = posixpath.split(owner)
    rels = posixpath.join(folder, "_rels", filename + ".rels")
    entries = ET.fromstring(z.read(rels))
    attribute, value = ("Type", REL + "officeDocument") if identity is None else ("Id", identity)
    selected = [item for item in entries if item.get(attribute) == value]
    if len(selected) != 1:
        raise InvalidPackage(f"Неоднозначная или отсутствующая связь {identity} в {rels}")
    item = selected[0]
    if item.get("TargetMode", "Internal") != "Internal":
        raise InvalidPackage(f"Внешняя связь в {rels}")
    part = posixpath.normpath(posixpath.join(folder, item.attrib["Target"])).lstrip("/")
    z.getinfo(part)
    return part, item.attrib["Type"]


def selected_part(z: ZipFile, req: Request) -> str:
    book, _ = link(z, "")
    manifest = ET.fromstring(z.read("[Content_Types].xml"))
    defaults = {item.get("Extension"): item.get("ContentType") for item in manifest if item.get("Extension")}
    types = {item.get("PartName"): item.get("ContentType")
             for item in manifest if item.get("PartName")}
    content_type = types.get("/" + book, defaults.get(book.rsplit(".", 1)[-1]))
    if content_type != BOOK_TYPE:
        if content_type and any(marker in content_type for marker in (
            "macroEnabled", "template.main", "wordprocessingml.document.main", "presentationml.presentation.main",
        )):
            raise req.failure(Code.UNSUPPORTED_WORKBOOK_FORMAT, f"Тип книги: {content_type}")
        raise InvalidPackage(f"Некорректный тип части {book}: {content_type}")
    root = ET.fromstring(z.read(book))
    if root.tag != f"{{{MAIN}}}workbook":
        raise InvalidPackage(f"Некорректная часть книги {book}")
    title = req.config.sheet
    req.sheet = title
    matches = [s for s in root.findall(f"{{{MAIN}}}sheets/{{{MAIN}}}sheet") if s.get("name") == title]
    parameter = f"{req.source.value}.sheet"
    if not matches:
        raise req.failure(Code.MISSING_SHEET, f"Лист {title!r} отсутствует", profile_parameter=parameter)
    if len(matches) != 1:
        raise InvalidPackage(f"Повтор имени {title!r} в {book}")
    part, kind = link(z, book, identity=matches[0].attrib[f"{{{REL[:-1]}}}id"])
    if kind == REL + "chartsheet":
        if types.get("/" + part) != "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml":
            raise InvalidPackage(f"Неверный тип части листа-диаграммы {part}")
        raise req.failure(Code.UNSUPPORTED_SHEET_TYPE, f"Лист-диаграмма {title}", profile_parameter=parameter)
    if kind != REL + "worksheet" or types.get("/" + part, defaults.get(part.rsplit(".", 1)[-1])) != SHEET_TYPE:
        raise InvalidPackage(f"Нарушена связь или тип части {part}")
    return part


def rows(z: ZipFile, part: str, req: Request) -> Generator[tuple[int, dict[int, ET.Element]], None, None]:
    previous = 0
    with req.managed(z.open(part), part) as stream:
        parents = []
        for event, element in ET.iterparse(stream, events=("start", "end")):
            if event == "start":
                if not parents and element.tag != f"{{{MAIN}}}worksheet":
                    raise InvalidPackage(f"Некорректная часть листа {part}")
                parents.append(element)
                continue
            parents.pop()
            if element.tag != f"{{{MAIN}}}row" or not parents or parents[-1].tag != f"{{{MAIN}}}sheetData":
                continue
            with decoding(f"Строка в {part}"):
                number = int(element.get("r", previous + 1))
            if not previous < number <= MAX_ROW:
                raise InvalidPackage(f"Неверный номер строки {number} в {part}")
            physical = {}
            previous_column = 0
            for cell in element.findall(f"{{{MAIN}}}c"):
                address = cell.get("r")
                with decoding(f"Адрес {address} в {part}"):
                    row, column = coordinate_to_tuple(address) if address else (number, previous_column + 1)
                if row != number or not previous_column < column <= MAX_COL:
                    raise InvalidPackage(f"Неверный адрес {address} в {part}")
                physical[column] = cell
                previous_column = column
            yield number, physical
            previous = number
            parents[-1].remove(element)
            element.clear()


@dataclass(frozen=True)
class Area:
    row: int
    column: int
    bounds: tuple[int, int, int, int]
    kind: str
    reference: str


def areas(z: ZipFile, part: str, req: Request) -> list[Area]:
    found = []
    with req.managed(rows(z, part, req), part) as stream:
        for row, physical in stream:
            for column, cell in physical.items():
                formula = cell.find(f"{{{MAIN}}}f")
                if formula is None:
                    continue
                address = f"{get_column_letter(column)}{row}"
                if formula.get("t", "normal") in ("normal", "shared"):
                    cache = cell.get("t", "n")
                    if cache not in ("str", "n", "b", "e", "d"):
                        found.append(Area(row, column, (column, row, column, row), cache, address))
                    continue
                reference = formula.get("ref", address)
                with decoding(f"Область {reference} в {part}"):
                    bounds = range_boundaries(reference)
                if any(v is None for v in bounds):
                    raise InvalidPackage(f"Некорректная область формулы {reference}")
                left, top, right, bottom = bounds
                if not (1 <= left <= column <= right <= MAX_COL and 1 <= top <= row <= bottom <= MAX_ROW):
                    raise InvalidPackage(f"Некорректная область {reference} в {address}")
                found.append(Area(row, column, bounds, formula.attrib["t"], reference))
    return found


def unsupported(req: Request, area: Area, ids: list[str]) -> ReadFailure:
    address = f"{get_column_letter(area.column)}{area.row}"
    return req.failure(Code.UNSUPPORTED_FORMULA_TYPE,
                       f"Формула {area.kind}, якорь {address}, пересечение области {area.reference}",
                       row=area.row, column=area.column, cell_address=address,
                       field_id=ids[0] if len(ids) == 1 else None)


def map_headers(req: Request, headers: dict[str, list[int]]) -> dict[str, int]:
    columns = {}
    errors = []
    for i, field in enumerate(req.profile.fields):
        name = field.old_column if req.source is DataSource.OLD else field.new_column
        found = headers.get(name, [])
        if len(found) == 1:
            columns[field.id] = found[0]
        else:
            code = Code.AMBIGUOUS_COLUMN if found else Code.MISSING_COLUMN
            errors.append(req.diagnostic(code, f"Заголовок {name!r}: совпадений {len(found)}",
                                        profile_parameter=f"fields[{i}].{req.source.value}_column",
                                        row=req.config.header_row, field_id=field.id,
                                        conflicting_columns=tuple(found)))
    if errors:
        raise ReadFailure(*errors)
    return columns


def raw_value(xml: ET.Element, public: Any, epoch: str) -> RawCell:
    kind = xml.get("t", "n")
    formula = xml.find(f"{{{MAIN}}}f")
    value_node = xml.find(f"{{{MAIN}}}v")
    literal = None if value_node is None else value_node.text
    value = public.value
    if formula is not None:
        if len(xml.findall(f"{{{MAIN}}}f")) != 1 or len(xml.findall(f"{{{MAIN}}}v")) > 1:
            raise InvalidPackage(f"Повтор формулы или кэша в {public.coordinate}")
        if kind in ("e", "d") and value_node is not None and not literal:
            raise InvalidPackage(f"Пустое значение типа {kind} в {public.coordinate}")
        if kind == "b" and literal not in (None, "0", "1"):
            raise InvalidPackage(f"Некорректный логический кэш в {public.coordinate}")
    if kind == "e" and literal:
        value = ExcelCellError(literal)
    elif kind == "d" and literal and not isinstance(value, (time, timedelta)):
        with decoding(f"ISO-дата в {public.coordinate}"):
            value = ExcelDateValue(literal, "iso", None, *excel_date_parts(literal, "iso", None))
    elif kind == "n" and literal and not is_timedelta_format(public.number_format):
        # Классификатор ищет буквы y/d/h/s, в том числе внутри декоративных литералов.
        tokens = re.sub(r'"[^"]*"|\\.|_.|\*.', "", public.number_format).split(";")[0].lower()
        tokens = re.sub(r"\[[^]]*\]", "", tokens)
        fmt = is_datetime(tokens)
        if fmt == "time" and "m" in tokens and not any(unit in tokens for unit in ("h", "s")):
            fmt = "date"
        if fmt in ("date", "datetime"):
            with decoding(f"Серийная дата в {public.coordinate}"):
                value = ExcelDateValue(literal, "serial", epoch, *excel_date_parts(literal, "serial", epoch))
        elif fmt == "time" and isinstance(value, datetime):
            value = value.time()
    elif kind == "str" and value_node is not None and literal is None:
        value = ""
    if formula is not None:
        if value_node is None or (literal is None and kind in ("n", "b")):
            value = None
        return FormulaCell(value, formula.text)
    return value


def read_rows(z: ZipFile, part: str, wb: Any, req: Request) -> RawTable:
    special = areas(z, part, req)
    cfg = req.config
    for area in special:
        if area.bounds[1] <= cfg.header_row <= area.bounds[3]:
            raise unsupported(req, area, [])
    if req.config.sheet not in wb.sheetnames:
        raise InvalidPackage(f"Лист {req.config.sheet!r} отсутствует в представлении openpyxl")
    ws = wb[req.config.sheet]
    if not hasattr(ws, "reset_dimensions"):
        raise InvalidPackage(f"Тип листа {req.config.sheet!r} расходится с частью {part}")
    ws.reset_dimensions()
    epoch = "1904" if wb.epoch.year == 1904 else "1900"
    result = []
    columns = None
    by_column: dict[int, list[str]] = {}
    with (
        req.managed(ws.iter_rows(min_row=cfg.header_row, max_row=cfg.last_row), "поток openpyxl") as values,
        req.managed(rows(z, part, req), part) as metadata,
    ):
        api_row = cfg.header_row - 1
        for number, physical in metadata:
            if number < cfg.header_row:
                continue
            if cfg.last_row is not None and number > cfg.last_row:
                break
            if columns is None and number > cfg.header_row:
                map_headers(req, {})
            # Если открытый поток остановится на ISO-литерале, известна исходная ячейка.
            for column, cell in physical.items():
                if cell.get("t") != "d":
                    continue
                literal = cell.findtext(f"{{{MAIN}}}v")
                if literal:
                    try:
                        from_ISO8601(literal)
                    except ValueError as exc:
                        ids = by_column.get(column, [])
                        address = f"{get_column_letter(column)}{number}"
                        raise req.failure(Code.INVALID_WORKBOOK, f"{part}, {address}: {exc}",
                                          row=number, column=column, cell_address=address,
                                          field_id=ids[0] if len(ids) == 1 else None) from exc
            while api_row < number:
                with decoding(f"Значения в {part}, строка {number}"):
                    public_row = next(values, ())
                api_row += 1
            indexed = {c.column: c for c in public_row if hasattr(c, "column")}
            if indexed.keys() != physical.keys() or any(c.row != number for c in indexed.values()):
                raise InvalidPackage(f"Расходятся адреса XML и openpyxl в строке {number}")
            if number == cfg.header_row:
                headers: dict[str, list[int]] = {}
                for col, cell in physical.items():
                    value = indexed[col].value
                    if (cell.get("t") in ("s", "str", "inlineStr") and isinstance(value, str)
                            and cell.find(f"{{{MAIN}}}f") is None):
                        headers.setdefault(value, []).append(col)
                columns = map_headers(req, headers)
                for field, column in columns.items():
                    by_column.setdefault(column, []).append(field)
                for area in special:
                    left, top, right, bottom = area.bounds
                    if bottom <= number or top > (cfg.last_row or MAX_ROW):
                        continue
                    ids = [k for k, col in columns.items() if left <= col <= right]
                    if ids:
                        raise unsupported(req, area, ids)
                continue
            record: dict[str, RawCell] = {}
            for col, ids in by_column.items():
                value = raw_value(physical[col], indexed[col], epoch) if col in physical else None
                record.update(dict.fromkeys(ids, value))
            if has_row_content(record):
                result.append(RawRow(number, MappingProxyType(record)))
    if columns is None:
        columns = map_headers(req, {})
    return RawTable(req.source, cfg.sheet, MappingProxyType(columns), tuple(result), str(req.path))


def read_table(path: Path, profile: ProfileConfig, *, source: DataSource) -> TableReadResult:
    if not isinstance(path, Path) or not isinstance(profile, ProfileConfig) or not isinstance(source, DataSource):
        raise TypeError("Ожидаются Path, ProfileConfig и DataSource")
    req = Request(path, profile, source, profile.old if source is DataSource.OLD else profile.new)
    if path.suffix.lower() != ".xlsx":
        return TableReadResult(None, (req.diagnostic(Code.UNSUPPORTED_WORKBOOK_FORMAT, f"Расширение: {path.suffix}"),))
    for name in ("header_row", "last_row"):
        value = getattr(req.config, name)
        if value is not None and not 1 <= value <= MAX_ROW:
            req.sheet = req.config.sheet
            return TableReadResult(None, (req.diagnostic(Code.INVALID_TABLE_RANGE, f"{value} вне 1…{MAX_ROW}",
                                        profile_parameter=f"{source.value}.{name}"),))
    diagnostics = []
    table = None

    try:
        with ExitStack() as stack:
            output = NamedTemporaryFile(suffix=".xlsx", delete=False)
            stack.callback(req.cleanup, Path(output.name).unlink, output.name)
            stack.callback(req.cleanup, output.close, output.name)
            try:
                snapshot(req, output)
                z = ZipFile(output)
                stack.callback(req.cleanup, z.close, "ZIP")
                with decoding("Объявления книги и связи пакета"):
                    part = selected_part(z, req)
                with decoding("Открытие снимка openpyxl"):
                    try:
                        wb = load_workbook(output, read_only=True, data_only=True, keep_links=False)
                    except SyntaxError as exc:
                        # Ошибка синтаксиса XML может исходить из любого парсера openpyxl.
                        raise InvalidPackage(f"Повреждён XML книги: {exc}") from exc
                stack.callback(req.cleanup, wb.close, "книга")
                table = read_rows(z, part, wb, req)
            except ReadFailure as exc:
                diagnostics.extend(exc.diagnostics)
            except (BadZipFile, ET.ParseError, InvalidPackage) as exc:
                diagnostics.append(req.diagnostic(Code.INVALID_WORKBOOK, f"Чтение пакета XLSX: {exc}"))
            except OSError as exc:
                diagnostics.append(req.diagnostic(Code.WORKBOOK_READ_ERROR, f"Чтение источника или снимка: {exc}"))
    except OSError as exc:
        diagnostics.append(req.diagnostic(Code.WORKBOOK_READ_ERROR, f"Подготовка снимка: {exc}"))
    except BaseException as exc:
        for detail in req.cleanup_errors:
            exc.add_note(detail.message)
        raise
    diagnostics.extend(req.cleanup_errors)
    return TableReadResult(None if diagnostics else table, tuple(diagnostics))
