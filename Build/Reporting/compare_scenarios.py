"""Check the local ReportViewer scenario inputs and compare each consumer.

Usage: python -B compare_scenarios.py oracle net10 net472 win-x64
Requires Python 3.10+ and Poppler. Prints JSON and exits nonzero for any difference
in page count, first page dimensions, per-page text or flattened workbook values.
Coordinates are measured separately and are not a visual equivalence verdict.
"""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import xml.etree.ElementTree as ET

from compare_outputs import cells, check, pdf


def pages(path):
    tree = ET.fromstring(subprocess.check_output(["pdftotext", "-bbox", path, "-"]))
    return [[(word.text, float(word.get("xMin")), float(word.get("yMin")))
             for word in page.iterfind(".//{*}word")] for page in tree.iterfind(".//{*}page")]


def compare(source, target):
    expected = source / "Reference.pdf"
    actual = target / "Report.pdf"
    reference, result = pages(expected), pages(actual)
    left, right = pdf(expected), pdf(actual)
    same_pages = [[word[0] for word in page] for page in reference] == [
        [word[0] for word in page] for page in result]
    delta = None
    if same_pages:
        delta = max((max(abs(x1 - x2), abs(y1 - y2))
                     for a, b in zip(reference, result)
                     for (_, x1, y1), (_, x2, y2) in zip(a, b)), default=0)
    return dict(pages=right[0], dimensionsAndPageCount=left[:2] == right[:2],
                textByPage=same_pages and left[2] == right[2], maxWordOffsetPoints=delta,
                workbookValues=cells(source / "Reference.xlsx") == cells(target / "Report.xlsx"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("consumers", type=Path, nargs="+")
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
                             **compare(source, consumer / name)))
    print(json.dumps(rows, indent=2))
    if any(not (r["textByPage"] and r["dimensionsAndPageCount"] and r["workbookValues"]) for r in rows):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
