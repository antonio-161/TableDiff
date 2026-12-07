"""Генерация специальных OOXML-пакетов: python -m examples.stage3_books DIR."""

import argparse
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.utils.datetime import CALENDAR_MAC_1904

from examples.stage3_layout import generate as generate_layout

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SHEET = "xl/worksheets/sheet1.xml"


def template(mac: bool = False, chart: bool = False) -> dict[str, bytes]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    if mac:
        wb.epoch = CALENDAR_MAC_1904
    for number, fmt in enumerate(("yyyy-mm-dd", "hh:mm:ss", "[h]:mm:ss", "00000"), 1):
        ws.cell(number, 1, 1).number_format = fmt
    wb.create_sheet("Other")["A1"] = "Decoy"
    if chart:
        diagram = BarChart()
        diagram.add_data(Reference(ws, min_col=1, min_row=1, max_row=4))
        wb.create_chartsheet("Diagram").add_chart(diagram)
    memory = BytesIO()
    wb.save(memory)
    wb.close()
    with ZipFile(memory) as archive:
        return {key: archive.read(key) for key in archive.namelist()}


def sheet(rows: str) -> bytes:
    return f'<worksheet xmlns="{NS}"><sheetData>{rows}</sheetData></worksheet>'.encode()


def write(path: Path, parts: dict[str, bytes]) -> None:
    with ZipFile(path, "x", ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def literal(address: str, value: str) -> str:
    return f'<c r="{address}" t="inlineStr"><is><t>{value}</t></is></c>'


def row(number: int, cells: str) -> str:
    return f'<row r="{number}">{cells}</row>'


def generate(directory: Path) -> None:
    if directory.exists() and any(directory.iterdir()):
        raise ValueError(f"Для специальных книг нужен пустой каталог: {directory}")
    generate_layout(directory)
    base = template()

    def book(name: str, rows: str, parts: dict[str, bytes] = base) -> None:
        write(directory / (name + ".xlsx"), {**parts, SHEET: sheet(rows)})

    headers = (literal("A2", "ID") + literal("B2", "dup") + '<c r="C2"><v>42</v></c>'
               + literal("D2", "dup") + '<c r="E2" t="b"><v>1</v></c>'
               + '<c r="F2" t="str"><f>"Cache"</f><v>Cache</v></c>'
               + '<c r="G2" t="e"><v>#N/A</v></c>' + literal("H2", "#N/A"))
    book("headers", row(2, headers), template(chart=True))
    header = row(2, literal("A2", "ID") + literal("B2", "Value") + literal("C2", "Other"))
    values = ['<c r="B4" s="1"/>', literal("B5", ""), literal("B6", "  "),
              '<c r="B7"><v>0</v></c>', literal("B8", "0"), '<c r="B9" t="b"><v>0</v></c>',
              '<c r="B10"><v>-3</v></c>', '<c r="B11"><v>1.25</v></c>',
              '<c r="B12" t="e"><v>#N/A</v></c>', literal("B13", "#N/A"),
              '<c r="B14" s="1"><v>46000</v></c>', '<c r="B15" s="2"><v>0.5</v></c>',
              '<c r="B16" s="3"><v>1.5</v></c>', literal("B17", "00001"),
              '<c r="B18" s="4"><v>1</v></c>']
    book("values", header + "".join(row(i, literal(f"A{i}", str(i)) + cell)
                                    for i, cell in enumerate(["", *values], 3)))
    caches = ['<c r="B3"><f>1</f></c><c r="C3" t="str"><f>""</f><v/></c>',
              '<c r="B4"><f>1</f><v/></c>', '<c r="B5" t="b"><f>TRUE()</f><v/></c>',
              '<c r="B6"><f>3</f><v>3</v></c>', '<c r="B7" t="str"><f>"ok"</f><v>ok</v></c>',
              '<c r="B8" t="b"><f>TRUE()</f><v>1</v></c>',
              '<c r="B9" s="1"><f>46000</f><v>46000.000000001</v></c>',
              '<c r="B10" t="e"><f>NA()</f><v>#N/A</v></c>',
              '<c r="B11"><f t="shared" si="0" ref="B11:B12">ROW()</f><v>11</v></c>',
              '<c r="B12"><f t="shared" si="0"/><v>12</v></c>']
    book("formula_cache", header + "".join(row(i, v) for i, v in enumerate(caches, 3)))
    alt = {**base, "xl/sharedStrings.xml": f'<sst xmlns="{NS}"><si><t>ok</t></si></sst>'.encode()}
    alt["[Content_Types].xml"] = alt["[Content_Types].xml"].replace(b'</Types>', b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    alt["xl/_rels/workbook.xml.rels"] = alt["xl/_rels/workbook.xml.rels"].replace(b'</Relationships>', b'<Relationship Id="strings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
    book("alternative", header + row(3, '<c r="B3" t="s"><f>"ok"</f><v>0</v></c>')
         + row(4, '<c r="B4" t="inlineStr"><f>"ok"</f><is><t>ok</t></is></c>')
         + row(5, '<c r="B5" cm="1"><f>_xlfn.SEQUENCE(1)</f><v>1</v></c>'), alt)
    for kind in ("array", "dataTable"):
        for start in (1, 3, 20):
            anchor = f'<c r="A{start}"><f t="{kind}" ref="A{start}:B{start + 2}"/><v>1</v></c>'
            data = (row(1, anchor) + row(2, '<c r="B2" t="str"><v>Value</v></c>')
                    if start == 1 else header + row(start, anchor))
            book(f"{kind}_{start}", data)
    for mac, epoch, maximum in ((False, "1900", 2958465), (True, "1904", 2957003)):
        parts = template(mac)
        numbers = ["46000", "0", "59", "60", "61", "-1", str(maximum), str(maximum + 1),
                   "46000.000000001", "46000.999999999"]
        days = "".join(row(i, f'<c r="B{i}" s="1"><v>{v}</v></c>') for i, v in enumerate(numbers, 3))
        iso = ("2025-12-09T00:00:00.0000001", "2025-12-09T00:00:00Z", "2025-12-09T00:00:00+03:00")
        dates = "".join(row(i, f'<c r="B{i}" t="d"><v>{v}</v></c>') for i, v in enumerate(iso, 13))
        book("dates_" + epoch, header + days + dates + row(16, '<c r="B16" s="2"><v>2.5</v></c>')
             + row(17, '<c r="B17" s="3"><v>2.5</v></c>'), parts)
    book("bad_iso", header + row(3, '<c r="B3" t="d"><v>not-a-date</v></c>'))
    for rows_explicit, cells_explicit in ((True, True), (False, True), (True, False), (False, False)):
        first = row(1, literal("A1", "One"))
        last = row(8, literal("D8", "Four") + literal("E8", "Five"))
        if not rows_explicit:
            first = first.replace('row r="1"', 'row')
        if not cells_explicit:
            first = first.replace('c r="A1"', 'c')
            last = last.replace('c r="E8"', 'c')
        book(f"coords_{int(rows_explicit)}{int(cells_explicit)}", first + last)
    for absolute in (False, True):
        parts = dict(base)
        parts["_rels/.rels"] = parts["_rels/.rels"].replace(b'xl/workbook.xml', b'books/main.xml')
        parts["books/main.xml"] = parts.pop("xl/workbook.xml")
        parts["tables/chosen.xml"] = sheet(header)
        del parts[SHEET]
        rels = parts.pop("xl/_rels/workbook.xml.rels").replace(b'/xl/worksheets/sheet1.xml',
                    b'/tables/chosen.xml' if absolute else b'../tables/chosen.xml')
        for name in (b'styles.xml', b'theme/theme1.xml'):
            rels = rels.replace(b'Target="' + name, b'Target="/xl/' + name)
        parts["books/_rels/main.xml.rels"] = rels
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b'/xl/workbook.xml', b'/books/main.xml').replace(b'/xl/worksheets/sheet1.xml', b'/tables/chosen.xml')
        write(directory / f"package_{int(absolute)}.xlsx", parts)
    write(directory / "late_xml.xlsx", {**base, SHEET: sheet(header + row(1000, literal("A1000", "tail")))[:-1]})
    write(directory / "bad_workbook.xlsx", {**base, "xl/workbook.xml": b"<workbook"})
    write(directory / "missing_part.xlsx", {k: v for k, v in base.items() if k != SHEET})
    rels_key = "xl/_rels/workbook.xml.rels"
    write(directory / "broken_link.xlsx", {**base, rels_key: base[rels_key].replace(b'sheet1.xml', b'absent.xml')})
    write(directory / "wrong.xls", base)
    (directory / "bad_zip.xlsx").write_bytes(b"PK\x03\x04truncated")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    generate(parser.parse_args().directory)
