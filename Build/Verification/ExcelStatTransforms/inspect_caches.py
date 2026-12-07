"""Inspect the raw XLSX caches written by Capture-ExcelStatTransforms.ps1.

Usage: python -I inspect_caches.py <capture-directory>

Reads capture.json and stat-transforms.xlsx from the directory, checks every
saved formula cache against the live COM Value2 reading, checks the stored
formula text and future-function prefixes, compares numeric results with
50-digit reference values, and writes saved-caches.json next to the inputs.
Exits with 1 when the saved workbook disagrees with the capture record.
"""
from __future__ import annotations

import hashlib
import json
import math
import re
import struct
import sys
import zipfile
from decimal import Decimal, getcontext, localcontext
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
COM_ERRORS = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
}
FUTURE_FUNCTIONS = ("PHI", "GAUSS")
LEGACY_FUNCTIONS = ("FISHER", "FISHERINV", "STANDARDIZE")
PI = Decimal("3.14159265358979323846264338327950288419716939937510582097494459")
getcontext().prec = 80
getcontext().Emin = -999999999
getcontext().Emax = 999999999


def ordered_bits(value: float) -> int:
    bits = struct.unpack("<q", struct.pack("<d", value))[0]
    return bits if bits >= 0 else -(bits & 0x7FFFFFFFFFFFFFFF)


def ulps(a: float, b: float) -> int:
    return abs(ordered_bits(a) - ordered_bits(b))


def literal_args(formula: str) -> list[float] | None:
    """Evaluate a call whose arguments are numeric literals with ^, + and -."""
    match = re.fullmatch(r"=([A-Z]+)\((.*)\)", formula)
    if not match:
        return None
    values = []
    for arg in match.group(2).split(","):
        if not re.fullmatch(r"[-+0-9.E^]+", arg) or not arg:
            return None
        # Excel negation binds tighter than ^: -2^2 is 4.
        arg = re.sub(r"^-(\d+(?:\.\d+)?(?:E[+-]?\d+)?)\^", r"(-\1)^", arg)
        values.append(float(eval(arg.replace("^", "**"), {"__builtins__": {}})))
    return values


def erf_series(z: Decimal) -> Decimal:
    total, term, n = Decimal(0), z, 0
    while True:
        piece = term / (2 * n + 1)
        total += piece
        if abs(piece) < Decimal(10) ** -70 * max(abs(total), Decimal(10) ** -400):
            break
        n += 1
        term = -term * z * z / n
    return 2 * total / PI.sqrt()


def reference(function: str, args: list[float]):
    with localcontext() as ctx:
        ctx.prec = 80
        x = Decimal(args[0])
        if function == "FISHER":
            if abs(x) >= 1:
                return "#NUM!"
            if abs(x) < Decimal("1E-6"):
                return float(sum(x ** (2 * k + 1) / (2 * k + 1) for k in range(20)))
            return float(((1 + x) / (1 - x)).ln() / 2)
        if function == "FISHERINV":
            if abs(x) > 60:
                return math.copysign(1.0, args[0])
            if abs(x) < Decimal("1E-6"):
                return float(x - x ** 3 / 3 + 2 * x ** 5 / 15 - 17 * x ** 7 / 315)
            e = (2 * x).exp()
            return float((e - 1) / (e + 1))
        if function == "PHI":
            if abs(x) > 1000:
                return 0.0
            return float((-(x * x) / 2).exp() / (2 * PI).sqrt())
        if function == "GAUSS":
            if abs(args[0]) > 8:
                return math.copysign(0.5 - math.erfc(abs(args[0]) / math.sqrt(2)) / 2, args[0])
            return float(erf_series(x / Decimal(2).sqrt()) / 2)
        if function == "STANDARDIZE":
            mean, sd = Decimal(args[1]), Decimal(args[2])
            if sd <= 0:
                return "#NUM!"
            result = (x - mean) / sd
            if abs(result) > Decimal(sys.float_info.max):
                return "#NUM! (overflow)"
            return float(result)
    return None


def value_of(record: dict):
    kind = record["type"]
    if kind == "System.Double":
        return float(record["invariant"])
    if kind == "System.Int32":
        return COM_ERRORS[int(record["invariant"])]
    if kind == "System.Boolean":
        return record["invariant"] == "True"
    if kind == "System.String":
        return record["invariant"]
    return None


def main() -> int:
    directory = Path(sys.argv[1])
    capture = json.loads((directory / "capture.json").read_text(encoding="utf-8-sig"))
    workbook_path = directory / capture["file"]
    digest = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    problems = []
    if digest != capture["sha256"]:
        problems.append(f"SHA-256 {digest} differs from capture.json")

    with zipfile.ZipFile(workbook_path) as archive:
        book = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels.findall("rel:Relationship", NS)}
        sheets = {}
        for sheet in book.findall("m:sheets/m:sheet", NS):
            target = targets[sheet.get(f"{{{NS['r']}}}id")].lstrip("/")
            sheets[sheet.get("name")] = target if target.startswith("xl/") else "xl/" + target
        strings = []
        if "xl/sharedStrings.xml" in archive.namelist():
            for item in ET.fromstring(archive.read("xl/sharedStrings.xml")).findall("m:si", NS):
                strings.append("".join(t.text or "" for t in item.iter(f"{{{NS['m']}}}t")))
        cells = {}
        for name, part in sheets.items():
            for c in ET.fromstring(archive.read(part)).iter(f"{{{NS['m']}}}c"):
                f, v = c.find("m:f", NS), c.find("m:v", NS)
                cells[f"{name}!{c.get('r')}"] = {
                    "t": c.get("t"),
                    "cm": c.get("cm"),
                    "f": None if f is None else f.text,
                    "fAttributes": {} if f is None else dict(f.attrib),
                    "v": None if v is None else v.text,
                }
        metadata_part = "xl/metadata.xml" in archive.namelist()

    def saved_value(raw: dict):
        if raw["t"] == "e":
            return raw["v"]
        if raw["t"] == "str":
            return raw["v"] or ""
        if raw["t"] == "s":
            return strings[int(raw["v"])]
        if raw["t"] == "b":
            return raw["v"] == "1"
        return None if raw["v"] is None else float(raw["v"])

    inputs = {}
    for address, entry in capture["inputs"].items():
        raw = cells.get(address, {"t": None, "cm": None, "f": None, "fAttributes": {}, "v": None})
        live = value_of(entry["value2"])
        saved = saved_value(raw)
        if live != saved and not (live is None and saved is None):
            problems.append(f"{address}: saved {saved!r} but COM read {live!r}")
        inputs[address] = {"kind": entry["kind"], "xml": raw, "saved": saved}

    results = []
    for case in capture["cases"]:
        raw = cells[case["cell"]]
        live = value_of(case["value2"])
        saved = saved_value(raw)
        same = (isinstance(live, float) and isinstance(saved, float)
                and struct.pack("<d", live) == struct.pack("<d", saved)) or live == saved
        if not same:
            problems.append(f"{case['id']}: saved {saved!r} but COM read {live!r}")
        expected_f = case["formula2"][1:]
        for name in FUTURE_FUNCTIONS:
            expected_f = re.sub(rf"(?<![A-Z_.]){name}\(", f"_xlfn.{name}(", expected_f)
        if raw["f"] != expected_f:
            problems.append(f"{case['id']}: stored formula {raw['f']!r}, expected {expected_f!r}")
        for name in LEGACY_FUNCTIONS:
            if f"_xlfn.{name}(" in (raw["f"] or ""):
                problems.append(f"{case['id']}: unexpected prefix on {name}")
        row = {
            "id": case["id"],
            "cell": case["cell"],
            "category": case["category"],
            "formula2Written": case["formula2Written"],
            "formula2": case["formula2"],
            "storedFormula": raw["f"],
            "cellType": raw["t"] or "n",
            "cm": raw["cm"],
            "cache": raw["v"],
            "comValue2": case["value2"],
            "comText": case["text"],
            "cacheMatchesCom": same,
        }
        args = literal_args(case["formula2"])
        if args is not None:
            ref = reference(case["function"], args)
            row["referenceArguments"] = [repr(a) for a in args]
            row["reference"] = repr(ref) if isinstance(ref, float) else ref
            if isinstance(ref, float) and isinstance(saved, float):
                row["ulps"] = ulps(saved, ref)
            row["agrees"] = (isinstance(ref, float) and isinstance(saved, float) and row["ulps"] <= 1
                             and (saved == 0) == (ref == 0)) or (
                isinstance(ref, str) and isinstance(saved, str) and ref.startswith(saved))
        results.append(row)

    by_type = {}
    for row in results:
        by_type[row["cellType"]] = by_type.get(row["cellType"], 0) + 1
    prefixed = sum(1 for row in results if "_xlfn." in (row["storedFormula"] or ""))
    report = {
        "file": capture["file"],
        "sha256": digest,
        "bytes": workbook_path.stat().st_size,
        "excel": {k: capture[k] for k in ("excelVersion", "excelBuild", "executableVersion", "installedPlatform",
                                          "windowsLocale", "decimalSeparator", "useSystemSeparators")},
        "summary": {
            "cases": len(results),
            "cellTypes": by_type,
            "prefixedFormulas": prefixed,
            "dynamicArrayCellMetadata": sum(1 for row in results if row["cm"]),
            "metadataPart": metadata_part,
            "cacheMismatches": sum(1 for row in results if not row["cacheMatchesCom"]),
            "formula2Normalized": [row["id"] for row in results if row["formula2"] != row["formula2Written"]],
            "referenceChecked": sum(1 for row in results if "agrees" in row),
            "referenceDisagreements": [row["id"] for row in results if row.get("agrees") is False],
        },
        "problems": problems,
        "inputs": inputs,
        "cases": results,
    }
    (directory / "saved-caches.json").write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps(report["summary"], indent=2))
    for problem in problems:
        print("PROBLEM:", problem)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
