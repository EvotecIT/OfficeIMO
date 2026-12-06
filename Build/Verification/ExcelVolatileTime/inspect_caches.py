"""Verify the native captures without opening them in Excel or rewriting them."""

import argparse
from datetime import datetime
from decimal import Decimal
import hashlib
import json
from pathlib import Path
import posixpath
import xml.etree.ElementTree as ET
from zipfile import ZipFile


SS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
FORMULAS = {
    "Early!A1": "NOW()",
    "Early!A2": "NOW()",
    "Early!A3": "TODAY()",
    "Early!A4": "NOW()-NOW()",
    "Early!A5": "INT(NOW())-TODAY()",
    "Early!A6": "A1-Late!A1",
    "Early!A7": "RANDBETWEEN(7,7)",
    "Early!A8": "A7+1",
    "Late!A1": "NOW()",
    "Late!A2": "TODAY()",
    "Late!A3": "A1-Early!A1",
}
NOW_CELLS = ["Early!A1", "Early!A2", "Late!A1"]
TODAY_CELLS = ["Early!A3", "Late!A2"]
ZERO_CELLS = ["Early!A4", "Early!A5", "Early!A6", "Late!A3"]


def require(condition, message):
    if not condition:
        raise ValueError(message)


def read_pass(directory, record):
    path = directory / record["file"]
    require(hashlib.sha256(path.read_bytes()).hexdigest() == record["sha256"],
            f"{path.name}: SHA-256 mismatch")
    started = datetime.fromisoformat(record["calculationStartedLocal"])
    ended = datetime.fromisoformat(record["calculationEndedLocal"])
    with ZipFile(path) as workbook:
        book = ET.fromstring(workbook.read("xl/workbook.xml"))
        raw_epoch = book.find(f"{SS}workbookPr").get("date1904")
        require(raw_epoch in (None, "0", "false", "1", "true"), f"{path.name}: invalid date1904")
        epoch = 1904 if raw_epoch in ("1", "true") else 1900
        require(epoch == record["epoch"], f"{path.name}: date1904 mismatch")
        calc = book.find(f"{SS}calcPr").attrib
        require(calc.get("calcMode") == "manual" and calc.get("calcOnSave") in ("0", "false"),
                f"{path.name}: unexpected saved calculation mode")
        sheets = book.findall(f"{SS}sheets/{SS}sheet")
        order = [sheet.get("name") for sheet in sheets]
        require(order == ["Early", "Late"], f"{path.name}: unexpected sheet order")
        relationships = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
        targets = {part.get("Id"): part.get("Target") for part in relationships}
        cells = {}
        for sheet in sheets:
            target = targets[sheet.attrib[REL_ID]]
            part = target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target)
            for cell in ET.fromstring(workbook.read(part)).findall(f"{SS}sheetData/{SS}row/{SS}c"):
                name = f"{sheet.attrib['name']}!{cell.attrib['r']}"
                raw_type = cell.get("t")
                formula, raw_value = cell.findtext(f"{SS}f"), cell.findtext(f"{SS}v")
                require(raw_type in (None, "n") and raw_value is not None, f"{path.name} {name}: nonnumeric cache")
                require(formula == FORMULAS.get(name), f"{path.name} {name}: unexpected formula")
                live = record["value2"][name]
                require(live["type"] == "System.Double" and float(raw_value) == float(live["invariant"]),
                        f"{path.name} {name}: cache differs from pre-save Excel Value2")
                cells[name] = {"formula": formula, "xmlTypeAttribute": raw_type, "rawCache": raw_value}
        require(cells.keys() == FORMULAS.keys(), f"{path.name}: missing formula cells")
        parts = {name: hashlib.sha256(workbook.read(name)).hexdigest() for name in workbook.namelist()}

    values = {name: Decimal(cell["rawCache"]) for name, cell in cells.items()}
    now = values[NOW_CELLS[0]]
    require(all(values[name] == now for name in NOW_CELLS), f"{path.name}: unequal NOW caches")
    require(all(values[name] == int(now) for name in TODAY_CELLS), f"{path.name}: TODAY differs from INT(NOW())")
    require(all(values[name] == 0 for name in ZERO_CELLS), f"{path.name}: nonzero same-pass subtraction")
    require(values["Early!A7"] == 7 and values["Early!A8"] == 8,
            f"{path.name}: deterministic RANDBETWEEN controls differ")

    # These are modern dates, so Excel's 1900 serials include the fictitious leap day.
    base = datetime(1899, 12, 30) if epoch == 1900 else datetime(1904, 1, 1)
    day_bounds = [(stamp.replace(tzinfo=None) - base).days for stamp in (started, ended)]
    require(day_bounds[0] <= int(now) <= day_bounds[1], f"{path.name}: wrong local date serial")
    report = {
        "file": path.name, "epoch": epoch, "date1904Attribute": raw_epoch,
        "sheetOrder": order, "calcPr": calc, "cells": cells,
    }
    return report, parts


def inspect(directory):
    capture = json.loads((directory / "capture.json").read_text(encoding="utf-8"))
    records = {(record["epoch"], record["pass"]): record for record in capture["passes"]}
    require(len(capture["passes"]) == 4 and records.keys() == {(1900, 1), (1900, 2), (1904, 1), (1904, 2)},
            "Expected two passes for each epoch")
    reports = []
    differences = []
    for epoch in (1900, 1904):
        baseline, repeat = records[epoch, 1], records[epoch, 2]
        first, first_parts = read_pass(directory, baseline)
        second, second_parts = read_pass(directory, repeat)
        reports.extend((first, second))
        after_save = datetime.fromisoformat(repeat["calculationStartedLocal"]) - datetime.fromisoformat(
            baseline["saveCompletedLocal"])
        require(after_save.total_seconds() >= 2, f"{epoch}: less than two seconds from save to recalculation")
        changes = {}
        for name, a in first["cells"].items():
            b = second["cells"][name]
            if a["rawCache"] != b["rawCache"]:
                changes[name] = [a["rawCache"], b["rawCache"]]
        # If run across local midnight, the two TODAY cells may advance too.
        first_day = first["cells"][TODAY_CELLS[0]]["rawCache"]
        second_day = second["cells"][TODAY_CELLS[0]]["rawCache"]
        expected = NOW_CELLS + (TODAY_CELLS if first_day != second_day else [])
        require(changes.keys() == set(expected), f"{epoch}: unexpected cache changes: {list(changes)}")
        before, after = map(Decimal, changes[NOW_CELLS[0]])
        require(after > before, f"{epoch}: NOW did not advance")
        differences.append({
            "epoch": epoch, "elapsedAfterFirstSaveSeconds": after_save.total_seconds(),
            "nowDeltaSeconds": str((after - before) * 86400), "changedCaches": changes,
            "changedZipParts": sorted(name for name in first_parts.keys() | second_parts.keys()
                                      if first_parts.get(name) != second_parts.get(name)),
        })
    return {"passes": reports, "differences": differences}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="directory containing capture.json and four XLSX files")
    args = parser.parse_args()
    print(json.dumps(inspect(args.directory), indent=2))
