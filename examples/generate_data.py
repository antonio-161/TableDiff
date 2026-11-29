"""Создаёт синтетические книги для демонстрационных сценариев TableDiff."""

import argparse
import json
from datetime import date
from os.path import lexists
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryDirectory

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


EXAMPLES = Path(__file__).resolve().parent
PROFILES = EXAMPLES.parent / "profiles"
DATE_FORMAT = "yyyy-mm-dd"


def load_profile(name):
    with (PROFILES / f"{name}.json").open(encoding="utf-8") as source:
        return json.load(source)


def december(day):
    return date(2026, 12, day)


def price_tables():
    """Возвращает исходный и актуальный прайсы в заданном порядке строк."""
    series = [
        "Дверная ручка", "Мебельная ручка", "Крючок",
        "Петля", "Кронштейн", "Крепёжный комплект",
    ]
    defaults = {
        "finish": "матовое", "available": december(1), "reserve": None,
        "brand": "Форма", "pack": 1, "vat": 0.2, "currency": "RUB",
        "note": None,
    }
    # Исключения задают исходные значения для согласованных изменений.
    old_values = {
        1: {"price": 500, "stock": 20},
        2: {"price": 800},
        7: {"stock": 4, "available": december(3)},
        18: {"price": 0, "stock": 0},
        24: {"reserve": 0},
    }
    updates = {
        1: {
            "price": 550, "stock": 12, "finish": "сатин",
            "name": "Дверная ручка, вариант 1, сатин",
        },
        2: {"price": 720},
        3: {"name": "Дверная ручка, вариант 3, комплект"},
        4: {"note": "Проверить кратность"},
        7: {"stock": 10, "available": december(8)},
        12: {"finish": "полированное"},
        18: {"price": 50, "stock": 5},
        24: {"reserve": None},
    }
    old = {}
    for number in range(1, 37):
        group, variant = divmod(number - 1, 6)
        row = {
            **defaults, "sku": f"{number:05d}", "price": 100 + 10 * number,
            "stock": 10 + number,
            "name": f"{series[group]}, вариант {variant + 1}",
        }
        row.update(old_values.get(number, {}))
        old[number] = row

    added = [
        {
            **defaults, "sku": "00037", "name": "Дверная ручка, вариант 7",
            "price": 650, "stock": 14, "finish": "сатин",
            "available": december(10),
        },
        {
            **defaults, "sku": "00038", "name": "Крючок, вариант 7",
            "price": 190, "stock": 32, "available": december(10), "reserve": 4,
        },
        {
            **defaults, "sku": "00039",
            "name": "Крепёжный комплект, вариант 7",
            "price": 320, "stock": 9, "finish": "оцинкованное",
            "available": december(12),
        },
    ]
    # Артикулы 00035 и 00036 удалены. Остальные намеренно переставлены.
    even = range(34, 0, -2)
    odd = range(33, 0, -2)
    new = [{**old[n], **updates.get(n, {})} for n in even]
    new.extend(added)
    new.extend({**old[n], **updates.get(n, {})} for n in odd)
    return {"old": list(old.values()), "new": new}


def order_tables():
    """Создаёт два набора заказов со строками по составному ключу."""
    defaults = {"status": "Подтверждён", "carrier": "Транзит"}
    old = {}
    for number in range(1, 13):
        for position in (1, 2):
            order_no, line_no = f"Z-26{number:02d}", f"{position:02d}"
            old[order_no, line_no] = {
                **defaults, "order_no": order_no, "line_no": line_no,
                "qty": 2 * number + position, "due": december(10 + number),
                "buyer": "Ирина" if number % 2 else "Павел",
                "warehouse": "Север" if position == 1 else "Юг",
            }

    removed = {("Z-2611", "02"), ("Z-2612", "01")}
    updates = {
        ("Z-2601", "01"): {"qty": 5, "due": december(14)},
        ("Z-2603", "02"): {"qty": 6},
        ("Z-2604", "02"): {"buyer": "Ирина"},
        ("Z-2605", "01"): {
            "due": december(17), "status": "Перенесён", "warehouse": "Центр",
        },
        ("Z-2608", "02"): {"status": "В сборке"},
        ("Z-2610", "01"): {"qty": 24, "status": "Готов к отгрузке"},
    }
    new = {
        key: {**row, **updates.get(key, {})}
        for key, row in old.items()
        if key not in removed
    }
    for order_no, line_no, qty, day, warehouse in [
        ("Z-2603", "03", 4, 16, "Север"),
        ("Z-2613", "01", 12, 23, "Север"),
        ("Z-2613", "02", 7, 24, "Юг"),
    ]:
        new[order_no, line_no] = {
            **defaults, "order_no": order_no, "line_no": line_no, "qty": qty,
            "due": december(day), "buyer": "Ирина", "warehouse": warehouse,
        }

    # Номера заказов идут по убыванию, позиции внутри заказа по возрастанию.
    keys = sorted(new, key=lambda key: (-int(key[0][2:]), key[1]))
    return {"old": list(old.values()), "new": [new[key] for key in keys]}


def make_book(sheet_name, header_row, headers, rows):
    """Записывает таблицу и оформляет строку заголовков."""
    book = Workbook()
    sheet = book.active
    sheet.title = sheet_name
    body_font = Font(name="Arial", size=11)
    for row_number, values in enumerate([headers, *rows], start=header_row):
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_number, column, value)
            cell.font = body_font
            if isinstance(value, str):
                # Строки с ведущими нулями и текст с «=» остаются строками.
                cell.data_type = "s"
            elif isinstance(value, date):
                cell.number_format = DATE_FORMAT

    heading_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    heading_fill = PatternFill(fill_type="solid", fgColor="1E3A56")
    for cell in sheet[header_row]:
        cell.font = heading_font
        cell.fill = heading_fill
        width = max(15, len(cell.value) + 4)
        sheet.column_dimensions[cell.column_letter].width = width
    sheet.freeze_panes = f"A{header_row + 1}"
    return book


def business_book(scenario, side, profile, records):
    # Профиль задаёт сопоставляемые заголовки и границы. Здесь добавляются
    # исключённые столбцы и воспроизводится порядок исходных выгрузок.
    bounds = profile[side]
    headers = {
        field["id"]: field[f"{side}_column"] for field in profile["fields"]
    }
    if scenario == "prices":
        extra = {
            "pack": ("В упаковке", "Кратность"),
            "vat": ("НДС", "Ставка НДС"),
            "currency": ("Валюта", "Код валюты"),
            "note": ("Служебная пометка", "Заметка поставщика"),
        }
        new_order = (
            "name", "stock", "sku", "currency", "finish", "price", "note",
            "available", "brand", "pack", "reserve", "vat",
        )
        preface = [
            "Актуальный ассортимент", "Выгрузка поставщика · декабрь 2026",
        ]
    else:
        extra = {"carrier": ("Перевозчик", "Транспортная компания")}
        new_order = (
            "due", "order_no", "status", "warehouse", "line_no", "qty",
            "buyer", "carrier",
        )
        preface = [
            "План отгрузок", "Выгрузка отдела закупок", "Период: декабрь 2026",
        ]
    for field, (old_name, new_name) in extra.items():
        headers[field] = old_name if side == "old" else new_name
    columns = list(headers) if side == "old" else new_order
    rows = [[row[field] for field in columns] for row in records]
    if bounds["header_row"] + len(rows) != bounds["last_row"]:
        raise ValueError(f"Несовпадение диапазона: {scenario}/{side}")
    book = make_book(
        bounds["sheet"],
        bounds["header_row"],
        [headers[field] for field in columns],
        rows,
    )
    sheet = book.active
    if side == "new":
        for row_number, line in enumerate(preface, start=1):
            sheet.cell(row_number, 1, line).font = Font(name="Arial", size=11)

    if scenario == "prices":
        name_column = get_column_letter(columns.index("name") + 1)
        sheet.column_dimensions[name_column].width = 40
        vat_column = columns.index("vat") + 1
        first_data_row = bounds["header_row"] + 1
        for row_number in range(first_data_row, bounds["last_row"] + 1):
            sheet.cell(row_number, vat_column).number_format = "0%"
    else:
        # Эта строка должна остаться за пределами читаемого диапазона.
        comment = sheet.cell(
            bounds["last_row"] + 2, columns.index("status") + 1,
            "Сроки уточняются по пятницам",
        )
        comment.font = Font(name="Arial", size=11, italic=True)
    return book


def invalid_books():
    """Создаёт две базовые книги и варианты с одним дефектом в каждой."""
    profile = load_profile("invalid_prices")
    price_headers = [field["old_column"] for field in profile["fields"]]
    price_row = ("00001", 500, december(1))
    price_cases = {
        "prices_valid": [price_row],
        "prices_duplicate": [price_row, ("00001", 550, None)],
        "prices_duplicate_trimmed": [price_row, (" 00001 ", 550, None)],
        "prices_empty_key": [(None, 500, december(1))],
        "prices_missing_column": [price_row],
        "prices_text_number": [("00001", "500", december(1))],
        "prices_text_date": [("00001", 500, "2026-12-01")],
        "prices_numeric_key": [(1, 500, december(1))],
    }
    for name, rows in price_cases.items():
        headers = price_headers.copy()
        if name == "prices_missing_column":
            headers[1] = "Стоимость"
        book = make_book(profile["old"]["sheet"], 1, headers, rows)
        if name == "prices_numeric_key":
            book.active["A2"].number_format = "00000"
        yield name, book

    profile = load_profile("invalid_orders")
    order_headers = [field["old_column"] for field in profile["fields"]]
    for name, position in [
        ("orders_valid", "02"),
        ("orders_duplicate", "01"),
        ("orders_empty_component", None),
    ]:
        rows = [("Z-2601", "01", 3), ("Z-2601", position, 4)]
        yield name, make_book(profile["old"]["sheet"], 1, order_headers, rows)


def generate(destination):
    books = {}
    scenarios = {"prices": price_tables(), "orders": order_tables()}
    for scenario, tables in scenarios.items():
        profile = load_profile(scenario)
        for side, rows in tables.items():
            books[Path(f"{scenario}_{side}.xlsx")] = business_book(
                scenario, side, profile, rows,
            )
    for name, book in invalid_books():
        books[Path("invalid") / f"{name}.xlsx"] = book

    # Проверяем весь комплект заранее и сохраняем во временный каталог.
    # Режим xb дополнительно защищает файл, появившийся после проверки.
    for name in books:
        target = destination / name
        if lexists(target):
            raise FileExistsError(
                f"Файл уже существует: {target}. Укажите новый каталог."
            )
    with TemporaryDirectory(prefix="tablediff-data-") as temporary:
        staging = Path(temporary)
        (staging / "invalid").mkdir()
        for name, book in books.items():
            book.save(staging / name)
        (destination / "invalid").mkdir(parents=True, exist_ok=True)
        for name in books:
            source_path = staging / name
            target_path = destination / name
            with source_path.open("rb") as source:
                with target_path.open("xb") as target:
                    copyfileobj(source, target)
    return len(books)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "data_dir", nargs="?", type=Path, default=EXAMPLES / "data",
    )
    destination = parser.parse_args().data_dir
    try:
        count = generate(destination)
    except (OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")
    print(f"Создано книг: {count}. Каталог: {destination}")


if __name__ == "__main__":
    main()
