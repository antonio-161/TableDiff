"""Физические адреса задаются вручную независимо от размера листа."""

from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from examples.stage3_layout import generate, layout_part


def test_layout_variants(tmp_path: Path) -> None:
    generate(tmp_path)
    for label, dimension in (
        ("exact", "B2:E1200"), ("absent", None), ("short", "B2:E3"),
        ("narrow", "A1:A1200"), ("large", "A1:XFD1048576"),
    ):
        with ZipFile(tmp_path / f"layout_{label}.xlsx") as archive:
            root = ET.fromstring(archive.read(layout_part(archive)))
            size = root.find("{*}dimension")
            assert (size.get("ref") if size is not None else None) == dimension
            cells = {
                cell.attrib["r"]: cell.findtext("{*}is/{*}t")
                for cell in root.findall(".//{*}c")
            }
            assert cells == {
                "B2": "ID", "B3": "first", "B500": None,
                "B1000": "last", "B1100": "tail", "E1200": "outside",
            }
