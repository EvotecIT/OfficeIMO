"""Check the local ReportViewer scenario inputs and compare each consumer.

Usage: python -B compare_scenarios.py oracle net10 net472 win-x64
Requires Python 3.10+ and Poppler. Prints JSON and exits nonzero for any difference
in page count, page dimensions, per-page text or ordered workbook values, types or formulas.
Use --appearance for per-page RGB measurements. Coordinates and RGB metrics are
reported separately and do not constitute a visual equivalence verdict.
"""
import argparse
import hashlib
import json
import subprocess
import xml.etree.ElementTree as ET
from functools import lru_cache
from pathlib import Path
from struct import iter_unpack

from compare_outputs import check, pdf, workbook_cells


def pages(path):
    tree = ET.fromstring(subprocess.check_output(["pdftotext", "-bbox", path, "-"]))
    sizes, words = [], []
    for page in tree.iterfind(".//{*}page"):
        sizes.append((float(page.attrib["width"]), float(page.attrib["height"])))
        words.append([(word.text, float(word.attrib["xMin"]), float(word.attrib["yMin"]))
                      for word in page.iterfind(".//{*}word")])
    return sizes, words


@lru_cache(maxsize=6)
def raster(path, number):
    # Poppler emits a single binary PPM to stdout. Never persist the rendered page.
    run = subprocess.run(["pdftoppm", "-r", "72", "-f", str(number), "-l", str(number),
                          "-singlefile", path], capture_output=True, check=True)
    magic, dimensions, maximum, data = run.stdout.split(b"\n", 3)
    width, height = map(int, dimensions.split())
    if (magic, maximum, len(data)) != (b"P6", b"255", width * height * 3):
        raise ValueError(f"Unexpected Poppler raster for page {number}")
    return (width, height), data, len(run.stderr.splitlines())


def appearance(expected, actual, number):
    size, source, source_messages = raster(expected, number)
    result_size, output, output_messages = raster(actual, number)
    check(result_size, size, f"page {number} raster dimensions")
    painted = changed = 0
    for a, b in zip(iter_unpack("BBB", source), iter_unpack("BBB", output)):
        if a == b == (255, 255, 255):
            continue
        painted += 1
        if a != b and any(abs(x - y) > 16 for x, y in zip(a, b)):
            changed += 1
    return dict(page=number, paintedPixels=painted, changedPixels=changed,
                changedFraction=changed / painted if painted else 0,
                referenceDiagnosticLines=source_messages, outputDiagnosticLines=output_messages)


def compare_workbooks(expected, actual):
    left, right = workbook_cells(expected), workbook_cells(actual)
    a, b = ([cell for sheet in sheets for cell in sheet] for sheets in (left, right))
    return dict(workbookValues=[cell[0] for cell in a] == [cell[0] for cell in b],
                workbookTypesAndFormulas=[cell[1:] for cell in a] == [cell[1:] for cell in b],
                referenceCellsBySheet=list(map(len, left)), outputCellsBySheet=list(map(len, right)))


def compare(source, target, measure_appearance=False):
    expected = source / "Reference.pdf"
    actual = target / "Report.pdf"
    reference_sizes, reference = pages(expected)
    result_sizes, result = pages(actual)
    left, right = pdf(expected), pdf(actual)
    same_pages = [[word[0] for word in page] for page in reference] == [
        [word[0] for word in page] for page in result]
    delta = None
    if same_pages:
        delta = max((max(abs(x1 - x2), abs(y1 - y2))
                     for a, b in zip(reference, result)
                     for (_, x1, y1), (_, x2, y2) in zip(a, b)), default=0)
    dimensions = left[:2] == right[:2] and reference_sizes == result_sizes and len(result_sizes) == right[0]
    comparison = dict(pages=right[0], dimensionsAndPageCount=dimensions,
                      textByPage=same_pages and left[2] == right[2], maxWordOffsetPoints=delta,
                      **compare_workbooks(source / "Reference.xlsx", target / "Report.xlsx"))
    if measure_appearance:
        comparison["appearance"] = ([appearance(expected, actual, page) for page in range(1, right[0] + 1)]
                                    if dimensions else None)
    return comparison


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("consumers", type=Path, nargs="+")
    parser.add_argument("--appearance", action="store_true", help="Compare RGB pages at 72 dpi with pdftoppm")
    args = parser.parse_args()
    manifest = json.loads((args.reference / "scenarios.json").read_text(encoding="utf-8-sig"))
    if not manifest or len(set(r["Scenario"] for r in manifest)) != len(manifest):
        raise ValueError("Expected distinct ReportViewer scenarios")
    rows = []
    for record in manifest:
        name = record["Scenario"]
        source = args.reference / name
        for key, file in [("Definition", "Report.rdlc"), ("Data", "sales.txt"),
                          ("Pdf", "Reference.pdf"), ("Workbook", "Reference.xlsx")]:
            check(hashlib.sha256((source / file).read_bytes()).hexdigest(), record[key].lower(), name + "/" + key)
        for consumer in args.consumers:
            rows.append(dict(scenario=name, consumer=consumer.name, producer=record["Producer"],
                             **compare(source, consumer / name, args.appearance)))
    print(json.dumps(rows, indent=2))
    if any(not (r["textByPage"] and r["dimensionsAndPageCount"] and r["workbookValues"]
                and r["workbookTypesAndFormulas"]) for r in rows):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
