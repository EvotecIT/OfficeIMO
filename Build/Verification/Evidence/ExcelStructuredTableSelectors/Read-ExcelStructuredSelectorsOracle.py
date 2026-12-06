"""Read the native XLSX originals without opening or rewriting them in Excel."""

import argparse
import hashlib
import json
from pathlib import Path
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile


S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REJECTED = "rejected"


def related_parts(package, owner):
    directory, name = posixpath.split(owner)
    rels = ET.fromstring(package.read(posixpath.join(directory, "_rels", name + ".rels")))
    return {
        rel.attrib["Id"]: posixpath.normpath(
            posixpath.join(directory, rel.attrib["Target"])
        ).lstrip("/")
        for rel in rels
        if rel.get("TargetMode") != "External"
    }


def xml_formula(node):
    if node is None:
        return None
    return {"text": node.text, "attributes": node.attrib}


def cache(cell, strings):
    if cell is None:
        return {"cellPresent": False, "kind": "absent"}
    value = cell.find(S + "v")
    text = value.text if value is not None else None
    cell_type = cell.get("t")
    result = {
        "cellPresent": True,
        "typeAttribute": cell_type,
        "valueElementPresent": value is not None,
        "valueText": text,
    }
    inline = cell.find(S + "is")
    if inline is not None:
        result.update(kind="inline-string", value="".join(inline.itertext()))
    elif text is None:
        result.update(kind="no-cached-value", value=None)
    elif cell_type in (None, "n"):
        number = int(text) if re.fullmatch(r"[+-]?[0-9]+", text) else float(text)
        result.update(kind="number", value=number)
    elif cell_type == "b":
        if text not in ("0", "1"):
            raise ValueError(f"Unexpected Boolean cache {text!r}")
        result.update(kind="boolean", value=text == "1")
    elif cell_type == "s":
        result.update(kind="shared-string", value=strings[int(text)])
    else:
        kinds = {"e": "error", "str": "string", "d": "date"}
        result.update(kind=kinds[cell_type], value=text)
    return result


def sheet_cells(root):
    return {cell.attrib["r"]: cell for cell in root.findall(f"{S}sheetData/{S}row/{S}c")}


def table_record(part, sheet, root, com):
    columns = root.findall(f"{S}tableColumns/{S}tableColumn")
    if [column.attrib["name"] for column in columns] != com["columnNames"]:
        raise ValueError(f"{part}: column names differ from ListObject")
    if root.attrib["ref"] != com["range"].replace("$", ""):
        raise ValueError(f"{part}: XML ref differs from ListObject")
    if (root.get("headerRowCount", "1") != "0") != com["showHeaders"]:
        raise ValueError(f"{part}: XML header state differs from ListObject")
    if (root.get("totalsRowCount", "0") != "0") != com["showTotals"]:
        raise ValueError(f"{part}: XML totals state differs from ListObject")
    return {
        "part": part,
        "sheet": sheet,
        "attributes": root.attrib,
        "listObject": com,
        "columns": [
            {
                "attributes": column.attrib,
                "calculatedColumnFormula": xml_formula(column.find(S + "calculatedColumnFormula")),
                "totalsRowFormula": xml_formula(column.find(S + "totalsRowFormula")),
            }
            for column in columns
        ],
    }


def inspect_original(path, snapshot, probes):
    with zipfile.ZipFile(path) as package:
        corrupt = package.testzip()
        if corrupt:
            raise ValueError(f"{path.name}: corrupt package member {corrupt}")
        workbook_part = "xl/workbook.xml"
        workbook = ET.fromstring(package.read(workbook_part))
        rels = related_parts(package, workbook_part)
        strings = []
        if "xl/sharedStrings.xml" in package.namelist():
            shared = ET.fromstring(package.read("xl/sharedStrings.xml"))
            strings = ["".join(item.itertext()) for item in shared.findall(S + "si")]
        sheets = {}
        tables = []
        com_tables = {table["name"]: table for table in snapshot["tables"]}
        for sheet in workbook.findall(f"{S}sheets/{S}sheet"):
            name = sheet.attrib["name"]
            part = rels[sheet.attrib[R + "id"]]
            root = ET.fromstring(package.read(part))
            sheets[name] = (part, sheet_cells(root))
            if root.find(S + "tableParts") is not None:
                sheet_rels = related_parts(package, part)
                for table in root.findall(f"{S}tableParts/{S}tablePart"):
                    table_part = sheet_rels[table.attrib[R + "id"]]
                    table_root = ET.fromstring(package.read(table_part))
                    tables.append(table_record(
                        table_part, name, table_root, com_tables[table_root.attrib["name"]]
                    ))
        if len(tables) != len(com_tables):
            raise ValueError(f"{path.name}: unexpected table inventory")

        defined_name = workbook.find(f"{S}definedNames/{S}definedName[@name='SelectedQty']")
        if defined_name is None or "=" + defined_name.text != snapshot["definedName"]:
            raise ValueError(f"{path.name}: stored SelectedQty differs from Excel RefersTo")

        records = {}
        for probe in probes:
            probe_id = probe["id"]
            part, cells = sheets[probe["sheet"]]
            cell = cells.get(probe["cell"])
            formula = None if cell is None else xml_formula(cell.find(S + "f"))
            if (formula is None) != (probe["outcome"] == REJECTED):
                raise ValueError(f"{path.name}: entry/storage mismatch for {probe_id}")
            typed_cache = cache(cell, strings)
            if formula and typed_cache["kind"] == "no-cached-value":
                raise ValueError(f"{path.name}: missing cache for {probe_id}")
            records[probe_id] = {
                "part": part,
                "formula2": snapshot["formula2"].get(probe_id),
                "storedFormula": formula,
                "cache": typed_cache,
            }

        core = ET.fromstring(package.read("docProps/core.xml"))
        personal_fields = {"creator", "lastModifiedBy"}
        if any(node.text for node in core if node.tag.rsplit("}", 1)[-1] in personal_fields):
            raise ValueError(f"{path.name}: workbook contains author metadata")
        if "xl/externalLinks/" in "\n".join(package.namelist()):
            raise ValueError(f"{path.name}: workbook contains an external link part")
        app = ET.fromstring(package.read("docProps/app.xml"))
        properties = {
            node.tag.rsplit("}", 1)[-1]: node.text
            for node in app
            if node.tag.rsplit("}", 1)[-1] in {"Application", "AppVersion"}
        }
        return {
            "file": path.name,
            "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
            "change": snapshot["change"],
            "packageApplicationProperties": properties,
            "calculationProperties": workbook.find(S + "calcPr").attrib,
            "beforeFullRebuild": snapshot["beforeFullRebuild"],
            "definedName": xml_formula(defined_name),
            "tables": tables,
            "probes": records,
        }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--check", action="store_true", help="Compare with the existing report.")
    options = parser.parse_args()
    directory = options.directory
    entry_path = directory / "formula2-entry.json"
    manifest = json.loads(entry_path.read_text(encoding="utf-8-sig"))
    provenance = {
        key: value for key, value in manifest.items() if key not in {"probes", "workbooks"}
    }
    provenance["entryLogSha256"] = hashlib.sha256(entry_path.read_bytes()).hexdigest()
    report = {
        "provenance": provenance,
        "formula2Entries": manifest["probes"],
        "workbooks": [
            inspect_original(directory / snapshot["file"], snapshot, manifest["probes"])
            for snapshot in manifest["workbooks"]
        ],
    }
    output = directory / "typed-xml-report.json"
    data = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    if options.check:
        if data != output.read_text(encoding="utf-8"):
            raise SystemExit("Typed XML report differs from the native originals or entry log.")
        print(f"Verified {len(report['workbooks'])} native originals.")
    else:
        output.write_text(data, encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
