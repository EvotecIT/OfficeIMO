"""Read the saved Excel evidence directly from its XLSX ZIP."""

import argparse
from collections import Counter
import csv
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CASE_FILE = Path(__file__).with_name("cases.tsv")


def require(ok, message):
    if not ok:
        raise ValueError(message)


def text_of(element):
    return "".join(node.text or "" for node in element.iter(MAIN + "t"))


def saved_formula(entry):
    # Observed Formula2 serialization for the two exceptional input tokens.
    formula = re.sub(r"(^|[,(])-0(?=[,)]|$)", r"\g<1>0", entry[1:])
    return formula.replace("9007199254740991", "9007199254740990")


def read_snapshot(path, cases):
    snapshot = {}
    hashes = {"(xlsx)": sha256(path.read_bytes()).hexdigest()}
    with ZipFile(path) as archive:
        require(archive.testzip() is None, f"{path}: ZIP CRC verification failed")
        names = archive.namelist()
        require(len(names) == len(set(names)), f"{path}: duplicate ZIP entries")

        def read_xml(part):
            data = archive.read(part)
            hashes[part] = sha256(data).hexdigest()
            return ET.fromstring(data)

        strings = [text_of(si) for si in read_xml("xl/sharedStrings.xml")]
        workbook = read_xml("xl/workbook.xml")
        require(workbook.find(MAIN + "fileVersion").get("appName") == "xl", "Expected Excel fileVersion")
        require(workbook.find(".//{*}absPath") is None, "Unexpected personal save path")
        core = read_xml("docProps/core.xml")
        for field in ("creator", "lastModifiedBy"):
            require(not core.findtext(f".//{{*}}{field}"), f"Unexpected personal metadata in {field}")
        links = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in read_xml("xl/_rels/workbook.xml.rels")
        }
        sheets = workbook.find(MAIN + "sheets")
        require([node.get("name") for node in sheets] == list(cases), "Unexpected sheet inventory")
        for sheet in sheets:
            name = sheet.attrib["name"]
            target = links[sheet.attrib[REL + "id"]]
            part = target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target)
            tree = read_xml(part)
            cells = {c.attrib["r"]: c for c in tree.iter(MAIN + "c")}
            expected_formula_cells = set()
            for row, case in enumerate(cases[name], start=2):
                address = f"B{row}"
                key = (name, address, case["case"])
                context = "!".join(key)
                label = cells[f"A{row}"]
                require(label.get("t") == "s" and strings[int(label.findtext(MAIN + "v"))] == case["case"],
                        f"{context}: label mismatch")
                kind, entry = case["kind"], case["entry"]
                cell = cells.get(address)
                if kind == "blank":
                    require(cell is None, f"{context}: expected a physically absent cell")
                    snapshot[key] = (None, None, None)
                    continue
                require(cell is not None, f"{context}: missing cell")
                cell_type = cell.get("t")
                formula = cell.find(MAIN + "f")
                value_node = cell.find(MAIN + "v")
                require(value_node is not None, f"{context}: missing v element")
                value = value_node.text or ""
                if kind == "formula":
                    expected_formula_cells.add(address)
                    require(formula is not None and not formula.attrib and formula.text == saved_formula(entry),
                            f"{context}: unexpected saved formula {None if formula is None else formula.text!r}")
                    if cell_type in (None, "n"):
                        require(Decimal(value).is_finite(), f"{context}: nonfinite numeric cache")
                    elif cell_type == "e":
                        require(value in {"#DIV/0!", "#N/A", "#NUM!", "#VALUE!"},
                                f"{context}: unexpected error token {value!r}")
                    else:
                        require(cell_type == "str" and value == "" and entry == '=""',
                                f"{context}: unexpected cache type {cell_type!r} and value {value!r}")
                else:
                    require(formula is None, f"{context}: input unexpectedly has a formula")
                    if kind == "text":
                        require(cell_type == "s" and strings[int(value)] == entry,
                                f"{context}: shared text mismatch")
                    elif kind == "boolean":
                        require(cell_type == "b" and value == {"FALSE": "0", "TRUE": "1"}[entry],
                                f"{context}: Boolean mismatch")
                    else:
                        require(kind == "number" and cell_type in (None, "n") and float(value) == float(entry),
                                f"{context}: numeric input mismatch")
                snapshot[key] = (cell_type, None if formula is None else formula.text, value)
            actual_formula_cells = {address for address, cell in cells.items() if cell.find(MAIN + "f") is not None}
            require(actual_formula_cells == expected_formula_cells, f"{name}: unexpected formula inventory")
    return snapshot, hashes


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--compare", type=Path, help="Compare raw caches with a separately saved replay")
    parser.add_argument("--dump", action="store_true", help="Print address, raw type, formula and value for every case")
    args = parser.parse_args()
    cases = {}
    with CASE_FILE.open(encoding="utf-8", newline="") as stream:
        for case in csv.DictReader(stream, delimiter="\t"):
            cases.setdefault(case["sheet"], []).append(case)

    snapshot, hashes = read_snapshot(args.workbook, cases)
    for part, digest in hashes.items():
        print(f"{digest}  {part}")
    for sheet in cases:
        counts = Counter(
            cell_type or "(implicit numeric)"
            for key, (cell_type, formula, _) in snapshot.items() if key[0] == sheet and formula is not None
        )
        print(f"{sheet}: {sum(counts.values())} formulas {dict(counts)}")
    if args.compare:
        replay, _ = read_snapshot(args.compare, cases)
        differences = [(key, old, replay[key]) for key, old in snapshot.items() if replay[key] != old]
        require(not differences, f"Replay differences: {differences}")
        print(f"Replay matched all {len(snapshot)} saved case records.")
    if args.dump:
        for (sheet, address, label), (cell_type, formula, value) in snapshot.items():
            print(f"{sheet}!{address}\t{label}\tt={cell_type!r}\tf={formula!r}\tv={value!r}")


if __name__ == "__main__":
    main()
