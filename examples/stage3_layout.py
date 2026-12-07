"""Синтетические варианты размеров для проверки читателя XLSX."""

import argparse
import posixpath
from copy import copy
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.styles import Font


def resolve(archive: ZipFile, owner: str, relationship: str) -> str:
    directory, filename = posixpath.split(owner)
    rels = posixpath.join(directory, "_rels", filename + ".rels")
    for entry in ET.fromstring(archive.read(rels)):
        if entry.get("Id") == relationship or entry.get("Type", "").endswith("/" + relationship):
            target = entry.attrib["Target"]
            return posixpath.normpath(posixpath.join(directory, target)).lstrip("/")
    raise ValueError(f"Связь {relationship} отсутствует в {rels}")


def layout_part(archive: ZipFile) -> str:
    workbook = resolve(archive, "", "officeDocument")
    sheets = ET.fromstring(archive.read(workbook)).findall(".//{*}sheet")
    sheet = next(item for item in sheets if item.get("name") == "Layout")
    rel_id = next(value for key, value in sheet.attrib.items() if key.endswith("}id"))
    return resolve(archive, workbook, rel_id)


def generate(directory: Path) -> None:
    directory.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Layout"
    sheet["B2"] = "ID"
    sheet["B3"] = "first"
    sheet["B500"].font = Font(bold=True)
    sheet["B1000"] = "last"
    sheet["B1100"] = "tail"
    sheet["E1200"] = "outside"
    workbook.create_sheet("Empty")
    memory = BytesIO()
    workbook.save(memory)
    workbook.close()
    with ZipFile(memory) as source:
        part = layout_part(source)
        for label, ref in {
            "exact": "B2:E1200", "absent": None, "short": "B2:E3",
            "narrow": "A1:A1200", "large": "A1:XFD1048576",
        }.items():
            root = ET.fromstring(source.read(part))
            dimension = root.find("{*}dimension")
            assert dimension is not None
            if ref is None:
                root.remove(dimension)
            else:
                dimension.set("ref", ref)
            with ZipFile(directory / f"layout_{label}.xlsx", "x") as output:
                for entry in source.infolist():
                    data = ET.tostring(root) if entry.filename == part else source.read(entry)
                    output.writestr(copy(entry), data)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    generate(parser.parse_args().directory)
