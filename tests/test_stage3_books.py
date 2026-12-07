"""Независимые ожидания для сохранённых частей пакета и публичного потока."""

import posixpath
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import datetime, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

import pytest
from openpyxl import load_workbook
from openpyxl.styles.numbers import is_datetime, is_timedelta_format
from openpyxl.utils import coordinate_to_tuple, get_column_letter

from examples.stage3_books import generate


@pytest.fixture(scope="module")
def books(tmp_path_factory: pytest.TempPathFactory) -> Path:
    directory = tmp_path_factory.mktemp("special")
    generate(directory)
    return directory


def target(z: ZipFile, owner: str, *, identity: str = "", kind: str = "") -> str:
    folder, name = posixpath.split(owner)
    links = ET.fromstring(z.read(posixpath.join(folder, "_rels", name + ".rels")))
    matches = [link for link in links if link.get("Id") == identity
               or (kind and link.attrib["Type"].endswith("/" + kind))]
    assert len(matches) == 1
    return posixpath.normpath(posixpath.join(folder, matches[0].attrib["Target"])).lstrip("/")


def parts(z: ZipFile, title: str) -> tuple[str, str]:
    book = target(z, "", kind="officeDocument")
    sheets = ET.fromstring(z.read(book)).findall(".//{*}sheet")
    selected, = (s for s in sheets if s.get("name") == title)
    identity, = (v for k, v in selected.attrib.items() if k.endswith("}id"))
    return book, target(z, book, identity=identity)


def xml(path: Path, title: str = "Data") -> ET.Element:
    with ZipFile(path) as z:
        return ET.fromstring(z.read(parts(z, title)[1]))


def cells(root: ET.Element) -> dict[str, ET.Element]:
    return {c.attrib["r"]: c for c in root.findall(".//{*}c")}


def raw(c: ET.Element) -> tuple[str, str | None]:
    kind = c.get("t", "n")
    return kind, c.findtext("{*}is/{*}t" if kind == "inlineStr" else "{*}v")


@contextmanager
def public(path: Path) -> Iterator:
    with path.open("rb") as stream:
        workbook = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
        try:
            yield workbook
        finally:
            workbook.close()


def test_headers(books: Path) -> None:
    path = books / "headers.xlsx"
    data = cells(xml(path))
    assert [raw(c) for c in data.values()] == [
        ("inlineStr", "ID"), ("inlineStr", "dup"), ("n", "42"), ("inlineStr", "dup"),
        ("b", "1"), ("str", "Cache"), ("e", "#N/A"), ("inlineStr", "#N/A")]
    assert data["F2"].findtext("{*}f") == '"Cache"'
    with public(path) as wb:
        assert wb.sheetnames == ["Data", "Other", "Diagram"]
        assert len(wb.chartsheets) == 1


def test_literal_values(books: Path) -> None:
    data = cells(xml(books / "values.xlsx"))
    assert "B3" not in data
    assert [raw(data[f"B{i}"]) for i in range(4, 19)] == [
        ("n", None), ("inlineStr", ""), ("inlineStr", "  "), ("n", "0"),
        ("inlineStr", "0"), ("b", "0"), ("n", "-3"), ("n", "1.25"),
        ("e", "#N/A"), ("inlineStr", "#N/A"), ("n", "46000"), ("n", "0.5"),
        ("n", "1.5"), ("inlineStr", "00001"), ("n", "1")]
    with public(books / "values.xlsx") as wb:
        assert wb["Data"]["B18"].number_format == "00000"


def verify_caches(path: Path) -> None:
    data = cells(xml(path))
    expected = {
        "B3": ("n", None), "C3": ("str", ""), "B4": ("n", ""), "B5": ("b", ""),
        "B6": ("n", "3"), "B7": ("str", "ok"), "B8": ("b", "1"), "B9": ("n", "46000.000000001"),
        "B10": ("e", "#N/A"), "B11": ("n", "11"), "B12": ("n", "12"),
    }
    for address, value in expected.items():
        assert data[address].find("{*}f") is not None
        assert raw(data[address]) == value, address
    for address, attrs in (("B11", {"t": "shared", "si": "0", "ref": "B11:B12"}),
                           ("B12", {"t": "shared", "si": "0"})):
        assert data[address].find("{*}f").attrib == attrs
    assert data["B9"].get("s") == "1"


def test_cache_control(books: Path, tmp_path: Path) -> None:
    source = books / "formula_cache.xlsx"
    verify_caches(source)
    changed = tmp_path / "mutant.xlsx"
    with ZipFile(source) as z, ZipFile(changed, "w") as output:
        sheet = parts(z, "Data")[1]
        for name in z.namelist():
            content = z.read(name)
            if name == sheet:
                root = ET.fromstring(content)
                c = cells(root)["C3"]
                c.remove(c.find("{*}v"))
                content = ET.tostring(root)
            output.writestr(name, content)
    with pytest.raises(AssertionError, match="C3"):
        verify_caches(changed)


def test_open_representations(books: Path) -> None:
    path = books / "alternative.xlsx"
    data = cells(xml(path))
    assert [raw(data[k]) for k in ("B3", "B4", "B5")] == [("s", "0"), ("inlineStr", "ok"), ("n", "1")]
    assert data["B5"].get("cm") == "1"
    assert data["B5"].findtext("{*}f") == "_xlfn.SEQUENCE(1)"
    with public(path) as wb:
        assert [wb["Data"][addr].value for addr in ("B3", "B4", "B5")] == ["ok", "ok", 1]


@pytest.mark.parametrize("kind", ["array", "dataTable"])
@pytest.mark.parametrize(("start", "ref"), [(1, "A1:B3"), (3, "A3:B5"), (20, "A20:B22")])
def test_ranges(books: Path, kind: str, start: int, ref: str) -> None:
    data = cells(xml(books / f"{kind}_{start}.xlsx"))
    assert data[f"A{start}"].find("{*}f").attrib == {"t": kind, "ref": ref}
    if start == 1:
        assert raw(data["B2"]) == ("str", "Value")
        assert data["B2"].find("{*}f") is None
    else:
        assert all(f"B{i}" not in data for i in range(start, start + 3))


@pytest.mark.parametrize(("epoch", "high", "overflow"), [
    ("1900", "2958465", "2958466"), ("1904", "2957003", "2957004")])
def test_dates(books: Path, epoch: str, high: str, overflow: str) -> None:
    path = books / f"dates_{epoch}.xlsx"
    with ZipFile(path) as z:
        book, _ = parts(z, "Data")
        props = ET.fromstring(z.read(book)).find("{*}workbookPr")
        assert props.get("date1904", "0") == ("1" if epoch == "1904" else "0")
    data = cells(xml(path))
    assert [raw(data[f"B{i}"]) for i in range(3, 18)] == [
        ("n", "46000"), ("n", "0"), ("n", "59"), ("n", "60"), ("n", "61"),
        ("n", "-1"), ("n", high), ("n", overflow), ("n", "46000.000000001"),
        ("n", "46000.999999999"), ("d", "2025-12-09T00:00:00.0000001"),
        ("d", "2025-12-09T00:00:00Z"), ("d", "2025-12-09T00:00:00+03:00"),
        ("n", "2.5"), ("n", "2.5")]
    with public(path) as wb:
        ws = wb["Data"]
        assert is_datetime(ws["B3"].number_format) == "date"
        clock = ws["B16"]
        assert is_datetime(clock.number_format) == "time"
        assert type(clock.value) is datetime and clock.value.hour == 12
        duration = ws["B17"]
        assert is_timedelta_format(duration.number_format)
        assert duration.value == timedelta(days=2, hours=12)


@pytest.mark.parametrize("absolute", [0, 1])
def test_package(books: Path, absolute: int) -> None:
    path = books / f"package_{absolute}.xlsx"
    with ZipFile(path) as z:
        assert parts(z, "Data") == ("books/main.xml", "tables/chosen.xml")
        links = ET.fromstring(z.read("books/_rels/main.xml.rels"))
        assert any(l.get("Target") == ("/tables/chosen.xml" if absolute else "../tables/chosen.xml") for l in links)
    with public(path) as wb:
        assert wb["Data"]["B2"].value == "Value"
        assert wb["Other"]["A1"].value == "Decoy"


@pytest.mark.parametrize("flags", ["11", "10", "01", "00"])
def test_coordinates(books: Path, flags: str) -> None:
    path = books / f"coords_{flags}.xlsx"
    previous = 0
    observed = []
    rows = xml(path).findall(".//{*}row")
    assert ("r" in rows[0].attrib) == (flags[0] == "1")
    assert ("r" in rows[0][0].attrib) == (flags[1] == "1")
    for r in rows:
        previous = int(r.get("r", previous + 1))
        column = 0
        for c in r:
            address = c.get("r", f"{get_column_letter(column + 1)}{previous}")
            number, column = coordinate_to_tuple(address)
            assert number == previous
            observed.append((address, raw(c)[1]))
    expected = [("A1", "One"), ("D8", "Four"), ("E8", "Five")]
    assert observed == expected
    with public(path) as wb:
        assert [(c.coordinate, c.value) for r in wb["Data"].rows for c in r if c.value] == expected


def test_corrupt_packages(books: Path) -> None:
    with pytest.raises(BadZipFile), ZipFile(books / "bad_zip.xlsx"):
        pass
    with ZipFile(books / "bad_workbook.xlsx") as z:
        with pytest.raises(ET.ParseError):
            ET.fromstring(z.read(target(z, "", kind="officeDocument")))
    for name, wanted in (("broken_link", "absent.xml"), ("missing_part", "sheet1.xml")):
        with ZipFile(books / f"{name}.xlsx") as z:
            _, part = parts(z, "Data")
            assert part.endswith("/" + wanted) and part not in z.namelist()
            assert ("xl/worksheets/sheet1.xml" in z.namelist()) == (name == "broken_link")
    with ZipFile(books / "late_xml.xlsx") as z:
        payload = z.read(parts(z, "Data")[1])
        assert b'r="A1000"' in payload
        with pytest.raises(ET.ParseError):
            ET.fromstring(payload)
    assert cells(xml(books / "wrong.xls"))
    assert raw(cells(xml(books / "bad_iso.xlsx"))["B3"]) == ("d", "not-a-date")
    with public(books / "bad_iso.xlsx") as wb, pytest.raises(ValueError, match="not-a-date"):
        list(wb["Data"].rows)


def test_layout_source(books: Path) -> None:
    for label in ("exact", "absent", "short", "narrow", "large"):
        path = books / f"layout_{label}.xlsx"
        assert not cells(xml(path, "Empty"))
        data = cells(xml(path, "Layout"))
        assert data["B500"].get("s") is not None
        selected = [(coordinate_to_tuple(address)[0], raw(c)[1]) for address, c in data.items()
                    if address.startswith("B") and address != "B2" and raw(c)[1] is not None]
        assert selected == [(3, "first"), (1000, "last"), (1100, "tail")]
        assert [i for i, _ in selected if i <= 1000] == [3, 1000]
        assert [i for i, _ in selected if i <= 2] == []
