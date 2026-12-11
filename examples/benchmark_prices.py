"""Три сквозных запуска CLI на прайсах по 10 000 строк. См. examples/STAGE6.md."""

import argparse
import hashlib
import json
import random
import statistics
import subprocess
import sys
import time
from contextlib import closing
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet

from examples.generate_data import EXAMPLES, business_book, load_profile, price_tables


def generate(directory: Path) -> tuple[Path, Path, Path]:
    profile = load_profile("prices")
    template = price_tables()["old"][0]
    old = directory / "prices_old.xlsx"
    new = directory / "prices_new.xlsx"
    profile_path = directory / "prices.json"
    for side, path in (("old", old), ("new", new)):
        numbers = list(range(1, 10001)) if side == "old" else [
            *range(1, 9981), *range(10001, 10021),
        ]
        random.Random(41 if side == "old" else 42).shuffle(numbers)
        records = [
            {**template, "sku": f"{n:05d}", "name": f"Товар {n:05d}",
             "price": 550 if side == "new" and n <= 100 else 500}
            for n in numbers
        ]
        profile[side]["last_row"] = profile[side]["header_row"] + len(records)
        with closing(business_book("prices", side, profile, records)) as book:
            book.save(path)
    profile_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2) + "\n",
                            encoding="utf-8")
    return old, new, profile_path


def sha256(path: Path) -> str:
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def check(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def keyed_rows(sheet: Worksheet, expected: range) -> dict[str, tuple[Cell, ...]]:
    rows = {}
    for row in sheet.iter_rows(min_row=2):
        key = row[0]
        if key.data_type != "s" or not isinstance(key.value, str):
            raise ValueError(f"{sheet.title}!{key.coordinate}: ожидался текстовый артикул")
        check(key.value not in rows, f"{sheet.title}!{key.coordinate}: повторный ключ")
        rows[key.value] = row
    check(set(rows) == {f"{n:05d}" for n in expected}, f"{sheet.title}: состав ключей")
    return rows


def verify(path: Path) -> None:
    # Ожидания заданы по сценарию независимо от ядра и writer.
    counters = {"Строк в старой таблице": 10000, "Строк в новой таблице": 10000,
                "Добавленные строки": 20, "Удалённые строки": 20,
                "Изменённые строки": 100, "Неизменившиеся строки": 9880,
                "Изменения полей": 100}
    with closing(load_workbook(path)) as book:
        summary = {row[0].value: row[1] for row in book["Сводка"].rows}
        check(summary["Статус"].value == "Сверка выполнена", "Статус сверки")
        for label, value in counters.items():
            check(summary[label].data_type == "n" and summary[label].value == value, label)
        check(book["Ошибки и предупреждения"].max_row == 1, "Диагностика")
        for title, keys in (("Добавленные строки", range(10001, 10021)),
                            ("Удалённые строки", range(9981, 10001))):
            sheet = book[title]
            headers = [cell.value for cell in sheet[1]]
            for sku, row in keyed_rows(sheet, keys).items():
                cells = dict(zip(headers, row, strict=True))
                check(cells["Цена"].data_type == "n" and cells["Цена"].value == 500, sku)
                check(cells["Дата наличия"].data_type == "d", f"{sku}: тип даты")

        sheet = book["Изменения"]
        headers = [c.value for c in sheet[1]]
        for sku, row in keyed_rows(sheet, range(1, 101)).items():
            cells = dict(zip(headers, row, strict=True))
            check(cells["Артикул"].value == sku and cells["Поле"].value == "Цена", sku)
            for label, value in (("Старое значение", 500), ("Новое значение", 550),
                                 ("Разность", 50), ("Изменение, %", 0.1)):
                cell = cells[label]
                check(cell.data_type == "n" and cell.value == value, f"{sku}: {label}")
            check(cells["Изменение, %"].number_format == "0.00%", f"{sku}: формат процента")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="новый каталог для входов и отчётов")
    args = parser.parse_args()
    directory = args.directory.resolve()
    try:
        directory.mkdir()
    except OSError as exc:
        parser.error(str(exc))

    old, new, profile = generate(directory)
    hashes = {path: sha256(path) for path in (old, new, profile)}
    for path, digest in hashes.items():
        print(f"{path.name}  {path.stat().st_size} B  SHA-256 {digest}", flush=True)
    times = []
    for run in range(1, 4):
        output = directory / f"report-{run}.xlsx"
        command = [sys.executable, "-m", "cli", "--old", str(old), "--new", str(new),
                   "--profile", str(profile), "--output", str(output)]
        start = time.perf_counter()
        result = subprocess.run(command, cwd=EXAMPLES.parent, stdin=subprocess.DEVNULL)
        elapsed = time.perf_counter() - start
        for path, digest in hashes.items():
            check(sha256(path) == digest, f"Изменён вход {path}")
        result.check_returncode()
        verify(output)
        times.append(elapsed)
        print(f"{output.name}  {output.stat().st_size} B  {elapsed:.3f} s  OK", flush=True)
    print(f"Медиана {statistics.median(times):.3f} s, диапазон {min(times):.3f}–{max(times):.3f} s")


if __name__ == "__main__":
    main()
