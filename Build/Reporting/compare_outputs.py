"""Compare trusted ReportViewer references with individual package consumer output directories.

Requires Python 3.10+ and Poppler pdfinfo and pdftotext on PATH. Pass the directory from
New-ReportViewerReference.ps1 followed by net10, net472 or win-x64 directories from
Test-ReportingPackages.ps1. Optional --order-pdf accepts the matching synthetic SAP order PDF.
Checks ordered values and page dimensions. It does not measure visual fidelity or SAP XLSX parity.
"""
import argparse
import hashlib
import json
from pathlib import Path
import re
import subprocess
import xml.etree.ElementTree as ET
import zipfile


def check(actual, expected, label):
    if actual != expected:
        raise ValueError(f"{label} differs from the reference")


def pdf(path):
    info = subprocess.check_output(["pdfinfo", path]).decode("utf-8", errors="replace")
    pages = int(re.search(r"Pages:\s+(\d+)", info)[1])
    size = re.search(r"Page size:\s+([\d.]+) x ([\d.]+) pts", info)
    text = subprocess.check_output(["pdftotext", "-enc", "UTF-8", "-layout", path, "-"])
    return pages, tuple(map(float, size.groups())), text.decode("utf-8").split()


def workbook_cells(path):
    """Retain the worksheet boundary and storage type of each populated cell."""
    def text(node):
        return "".join(part.text or "" for part in node.iterfind("./{*}t")) + "".join(
            part.text or "" for part in node.iterfind("./{*}r/{*}t"))

    with zipfile.ZipFile(path) as book:
        check(book.testzip(), None, path)
        strings = []
        if "xl/sharedStrings.xml" in book.namelist():
            strings = [text(item) for item in ET.fromstring(book.read("xl/sharedStrings.xml")).iterfind("./{*}si")]
        sheets = []
        relationships = ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))
        targets = {link.get("Id"): link.get("Target") for link in relationships}
        workbook = ET.fromstring(book.read("xl/workbook.xml"))
        for entry in workbook.iterfind("./{*}sheets/{*}sheet"):
            target = targets[entry.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")]
            sheet = ET.fromstring(book.read(target[1:] if target.startswith("/") else "xl/" + target))
            values = []
            for cell in sheet.iterfind("./{*}sheetData/{*}row/{*}c"):
                value = cell.findtext("{*}v")
                kind = cell.get("t", "n")
                if kind == "s":
                    index = int(value)
                    if index < 0 or index >= len(strings):
                        raise ValueError(f"Invalid shared string index {index}")
                    value, kind = strings[index], "text"
                elif kind == "inlineStr":
                    value, kind = text(cell.find("{*}is")), "text"
                formula = cell.find("{*}f")
                if value or formula is not None:
                    values.append((value, kind, None if formula is None else formula.text or ""))
            sheets.append(values)
        return sheets


def cells(path):
    return [value for sheet in workbook_cells(path) for value, _, _ in sheet if value]


def compare_sales(reference, outputs):
    fixtures = Path(__file__).resolve().parents[2] / "Sources/OfficeIMO.Reporting.Tests/Fixtures"
    manifest = json.loads((fixtures / "RegionalSales.provenance.json").read_text(encoding="utf-8-sig"))
    check(hashlib.sha256((fixtures / "RegionalSales.rdlc").read_bytes()).hexdigest(), manifest["sha256"], "RDLC")
    records = json.loads((reference / "producer.json").read_text(encoding="utf-8-sig"))
    for extension in ("pdf", "xlsx"):
        name = f"RegionalSales.microsoft.{extension}"
        record, = (r for r in records if r["File"] == name)
        check(record["InputSha256"].lower(), manifest["sha256"], "ReportViewer input")
        check(hashlib.sha256((reference / name).read_bytes()).hexdigest(), record["Sha256"].lower(), name)
    expected = manifest["expected"]
    pages = pdf(reference / "RegionalSales.microsoft.pdf")
    check(pages, (expected["pages"], tuple(expected["pagePoints"]), expected["pageText"].split()), "Microsoft PDF")
    layout = cells(reference / "RegionalSales.microsoft.xlsx")
    check(layout, ["Regional sales", "North", "37.5", "South", "7.5", "Grand total 45.0"], "Microsoft XLSX")
    rows = ["Region", "Amount"] + [str(row[key]) for row in manifest["inputs"] for key in ("Region", "Amount")]
    for folder in outputs:
        check(pdf(folder / "RegionalSales.pdf"), pages, f"{folder.name} PDF")
        check(cells(folder / "RegionalSales.layout.xlsx"), layout, f"{folder.name} layout XLSX")
        check(cells(folder / "RegionalSales.xlsx"), rows, f"{folder.name} tabular XLSX")
        print(f"{folder.name} passed RegionalSales PDF and both XLSX checks")


def compare_orders(reference, outputs):
    count, size, words = pdf(reference)
    check((count, size, "444.50" in words), (1, (612, 792), True), "SAP sample")
    for folder in outputs:
        pages, dimensions, text = pdf(folder / "Orders.pdf")
        check((pages, dimensions, "".join(text)), (count, size, "".join(words)), f"{folder.name} order PDF")
        check(cells(folder / "Orders.xlsx")[3:], [
            "ORD-1001", "Example Orchard", "125", "ORD-1002", "Sample Workshop", "79.5",
            "ORD-1003", "Demo Bakery", "240"
        ], f"{folder.name} saved rows")
        count_app, _, tokens = pdf(folder / "Pushed.pdf")
        check((count_app > 1, "600.00" in tokens, "444.50" in tokens), (True, True, False), "Application total")
        ids = [f"APP-{index:03d}" for index in range(1, 61)]
        check([word for word in tokens if word.startswith("APP-")], ids, "Application PDF rows")
        rows = [value for key in ids for value in (key, "Application customer", "10")]
        check(cells(folder / "Pushed.xlsx")[3:], rows, "Application workbook rows")
        print(f"{folder.name} passed SAP PDF content, saved rows and application data checks")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("outputs", nargs="+", type=Path)
    parser.add_argument("--order-pdf", type=Path)
    args = parser.parse_args()
    compare_sales(args.reference, args.outputs)
    if args.order_pdf:
        compare_orders(args.order_pdf, args.outputs)
