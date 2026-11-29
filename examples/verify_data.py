"""Проверка демонстрационных XLSX по утверждённым JSON-эталонам."""

import argparse
import json
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook


EXAMPLES = Path(__file__).resolve().parent
PROFILES = EXAMPLES.parent / "profiles"


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def sheet_source(path, sheet_name):
    with ZipFile(path) as archive:
        assert archive.testzip() is None, path
    workbook = load_workbook(path)
    assert workbook.sheetnames == [sheet_name], path
    sheet = workbook[sheet_name]
    assert not any(
        cell.data_type in {"f", "e"} for row in sheet.iter_rows() for cell in row
    ), path
    return sheet


def read_table(sheet, bounds, fields, side):
    headers = [cell.value for cell in sheet[bounds["header_row"]]]
    columns = {}
    for field in fields:
        name = field[f"{side}_column"]
        assert headers.count(name) == 1, (sheet.title, name)
        columns[field["id"]] = headers.index(name)

    records = []
    rows = sheet.iter_rows(
        min_row=bounds["header_row"] + 1, max_row=bounds["last_row"]
    )
    for row in rows:
        record = {}
        for field in fields:
            cell = row[columns[field["id"]]]
            value = cell.value
            if value is None:
                assert field["role"] != "key", cell.coordinate
            elif field["type"] == "date":
                assert cell.data_type == "d", cell.coordinate
                assert isinstance(value, datetime) and cell.is_date, cell.coordinate
                assert value == datetime.combine(value.date(), datetime.min.time())
                value = value.date().isoformat()
            elif field["type"] == "number":
                assert cell.data_type == "n" and type(value) in (int, float)
            else:
                assert cell.data_type == "s" and isinstance(value, str)
            record[field["id"]] = value
        records.append(record)
    return headers, records


def verify_scenario(root, scenario):
    profile = read_json(PROFILES / f"{scenario}.json")
    expected = read_json(EXAMPLES / "expected" / f"{scenario}.json")
    fields = profile["fields"]
    assert profile["version"] == 1
    assert len({field["id"] for field in fields}) == len(fields)
    ids = {
        role: [field["id"] for field in fields if field["role"] == role]
        for role in ("key", "compare", "info")
    }

    def key_of(record):
        return tuple(record[field] for field in ids["key"])

    headers = {}
    sheets = {}
    records = {}
    for side in ("old", "new"):
        bounds = profile[side]
        sheet = sheet_source(root / f"{scenario}_{side}.xlsx", bounds["sheet"])
        sheets[side] = sheet
        headers[side], table = read_table(sheet, bounds, fields, side)
        records[side] = {key_of(row): row for row in table}
        assert len(records[side]) == len(table), (scenario, side, "дубли")
        assert len(table) == expected["summary"][f"{side}_rows"]
    old, new = records["old"], records["new"]

    assert expected["status"] == "success" and expected["diagnostics"] == []
    changes = {
        (tuple(item["key"]), item["field"]): item for item in expected["changes"]
    }
    changed_keys = {key for key, _ in changes}
    for side, rows, keys in (
        ("new", expected["added"], new.keys() - old.keys()),
        ("old", expected["removed"], old.keys() - new.keys()),
    ):
        assert keys == {key_of(row) for row in rows}, (scenario, side)
        assert all(records[side][key_of(row)] == row for row in rows)
    assert old.keys() & new.keys() == changed_keys | {
        tuple(key) for key in expected["unchanged_keys"]
    }
    percent_fields = {field["id"] for field in fields if field.get("percent")}
    for key in old.keys() & new.keys():
        for field in ids["compare"]:
            before, after = old[key][field], new[key][field]
            item = changes.get((key, field))
            assert (before != after) == (item is not None), (scenario, key, field)
            if item is None:
                continue
            assert (before, after) == (item["before"], item["after"]), (key, field)
            assert item["info"] == {name: new[key][name] for name in ids["info"]}
            delta, percent = None, None
            if type(before) in (int, float) and type(after) in (int, float):
                delta = Decimal(str(after)) - Decimal(str(before))
                if field in percent_fields and before:
                    percent = delta / Decimal(str(before))
            for actual, name in ((delta, "delta"), (percent, "percent")):
                value = item[name]
                assert actual == (None if value is None else Decimal(str(value)))
    assert len(changes) == len(expected["changes"])
    assert len(changed_keys) == expected["summary"]["changed"]
    for key, source in (
        ("field_changes", "changes"), ("added", "added"),
        ("removed", "removed"), ("unchanged", "unchanged_keys"),
    ):
        assert expected["summary"][key] == len(expected[source])

    assert list(old) != list(new)
    assert headers["old"] != headers["new"]
    if scenario == "prices":
        assert all(len(header) == 12 for header in headers.values())
        assert all(len(key[0]) == 5 and key[0].startswith("0") for key in old | new)
        assert [int(key[0]) for key in old] == list(range(1, 37))
        assert [int(key[0]) for key in new] == (
            list(range(34, 0, -2)) + [37, 38, 39] + list(range(33, 0, -2))
        )
        assert old["00003",]["name"] != new["00003",]["name"]
        assert old["00005",]["reserve"] is new["00005",]["reserve"] is None
        assert sheets["old"]["L5"].value is None
        row = 4 + list(new).index(("00004",))
        assert sheets["new"][f"G{row}"].value == "Проверить кратность"
        assert sheets["old"].max_row == 37 and sheets["new"].max_row == 40
    else:
        assert all(len(header) == 8 for header in headers.values())
        assert len({key[0] for key in old}) == 12
        assert old["Z-2604", "02"]["buyer"] == "Павел"
        assert new["Z-2604", "02"]["buyer"] == "Ирина"
        for side, address in (("old", "E27"), ("new", "C31")):
            sheet = sheets[side]
            assert sheet[address].value == "Сроки уточняются по пятницам"
            assert sheet[address].row == profile[side]["last_row"] + 2
            assert sheet.max_row == sheet[address].row
            assert all(cell.value is None for cell in sheet[sheet.max_row - 1])
            key_columns = ["A", "B"] if side == "old" else ["B", "E"]
            for column in key_columns:
                assert sheet[f"{column}{sheet.max_row}"].value is None

    print(f"{scenario}: {expected['summary']}")


def verify_invalid(root):
    expected = read_json(EXAMPLES / "expected" / "invalid.json")
    assert expected["status"] == "failed"
    assert expected["summary"] is None and expected["cli_exit"] == "nonzero"
    assert expected["result_sheets"] == "headers_only"
    folder = root / "invalid"
    baselines = {}
    for scenario, last_row, expected_headers, expected_records in (
        ("prices", 2, ["Артикул", "Цена", "Дата наличия"],
         [{"sku": "00001", "price": 500, "available": "2026-12-01"}]),
        ("orders", 3, ["Заказ", "Позиция", "Количество"], [
            {"order_no": "Z-2601", "line_no": "01", "qty": 3},
            {"order_no": "Z-2601", "line_no": "02", "qty": 4},
         ]),
    ):
        profile = read_json(PROFILES / f"invalid_{scenario}.json")
        bounds = {**profile["old"], "last_row": last_row}
        sheet = sheet_source(folder / f"{scenario}_valid.xlsx", bounds["sheet"])
        headers, records = read_table(sheet, bounds, profile["fields"], "old")
        assert (headers, records) == (expected_headers, expected_records)
        assert sheet.max_row == last_row
        baselines[scenario] = (profile, sheet)

    for case in expected["cases"]:
        scenario = case["scenario"]
        profile, original = baselines[scenario]
        sheet = sheet_source(folder / f"{case['name']}.xlsx", profile["new"]["sheet"])
        extra_row = scenario == "prices" and case["error"] == "duplicate_key"
        assert sheet.max_row == original.max_row + int(extra_row), case["name"]
        assert sheet.max_column == original.max_column, case["name"]
        target = case["input"]
        cell = sheet[target["cell"]]
        assert cell.value == target["value"], case["name"]
        assert cell.data_type == target["cell_type"], case["name"]
        if "number_format" in case:
            assert cell.number_format == case["number_format"]
        for row in original.iter_rows():
            for source in row:
                if source.coordinate != cell.coordinate:
                    actual = sheet[source.coordinate]
                    assert (actual.value, actual.data_type) == (
                        source.value, source.data_type
                    ), case["name"]
        if case["error"] == "duplicate_key":
            key_values = []
            for row_number in case["rows"]:
                values = [
                    sheet.cell(row_number, column).value
                    for column in range(1, len(case["key"]) + 1)
                ]
                key_values.append([value.strip() for value in values])
            assert key_values == [case["key"], case["key"]]
            if extra_row:
                assert sheet["B3"].value == 550 and sheet["C3"].value is None
        elif case["error"] == "empty_key":
            assert any(other.value is not None for other in sheet[cell.row])
        elif case["error"] == "missing_column":
            assert case["missing_header"] not in [header.value for header in sheet[1]]
    assert len(list(folder.glob("*.xlsx"))) == len(expected["cases"]) + 2
    print(f"invalid: проверены {len(expected['cases'])} дефектов и две исходные книги")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("data_dir", nargs="?", type=Path, default=EXAMPLES / "data")
    args = parser.parse_args()
    for scenario in ("prices", "orders"):
        verify_scenario(args.data_dir, scenario)
    verify_invalid(args.data_dir)


if __name__ == "__main__":
    main()
