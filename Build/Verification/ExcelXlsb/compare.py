#!/usr/bin/env python3
"""Compare XLSX projections, unchanged XLSB saves and edited XLSB saves on both revisions."""

import argparse
from collections import deque
from hashlib import sha256
import json
from io import BytesIO
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
from urllib.parse import urlsplit, urlunsplit
import zipfile


HERE = Path(__file__).resolve().parent
READER = Path("OfficeIMO.Excel/Xlsb/XlsbWorkbookReader.cs")
TEST_PROJECT = Path("OfficeIMO.Excel.Tests/OfficeIMO.Excel.Tests.csproj")
CAPTURE = """            string? captureDirectory = Environment.GetEnvironmentVariable("OFFICEIMO_XLSB_CORPUS");
            if (!string.IsNullOrEmpty(captureDirectory)) {
                using var hash = System.Security.Cryptography.SHA256.Create();
                string name = BitConverter.ToString(hash.ComputeHash(packageBytes)).Replace("-", string.Empty);
                string capturePath = Path.Combine(captureDirectory, name + ".xlsb");
                lock (CaptureCorpusLock) {
                    if (!File.Exists(capturePath)) File.WriteAllBytes(capturePath, packageBytes);
                }
            }
"""
CAPTURE_INSERTION = "            ArgumentNullException.ThrowIfNull(packageBytes);"
READER_SIGNATURE = "        internal static XlsbWorkbook Load(byte[] packageBytes, XlsbImportOptions? options = null) {"
CORE_MODIFIED = "{http://purl.org/dc/terms/}modified"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
XSI_TYPE = "{http://www.w3.org/2001/XMLSchema-instance}type"
PACKAGE_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
OFFICE_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
STRICT_OFFICE_REL = "{http://purl.oclc.org/ooxml/officeDocument/relationships}"
VML_REL = "{urn:schemas-microsoft-com:office:office}relid"
SPREADSHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
CELL_REFERENCE = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})")


def run(command, cwd, **kwargs):
    return subprocess.run(command, cwd=cwd, check=True, text=True, **kwargs)


def run_locked(command, cwd, build_lock, **kwargs):
    if build_lock is not None:
        command = ["lockf", "-k", str(build_lock), *command]
    return run(command, cwd, **kwargs)


def source_path(checkout, relative):
    """Projects live under Sources; revisions before that move keep them at the repository root."""
    moved = checkout / "Sources" / relative
    return moved if moved.exists() else checkout / relative


def capture_test_inputs(checkout, destination, build_lock):
    destination.mkdir(parents=True)
    reader = source_path(checkout, READER)
    source = reader.read_text()
    anchor = READER_SIGNATURE + "\n" + CAPTURE_INSERTION
    if source.count(anchor) != 1:
        raise ValueError(f"Cannot locate the XLSB reader entry in {reader}")
    field = "        private static readonly object CaptureCorpusLock = new();\n\n"
    reader.write_text(source.replace(anchor, field + anchor + "\n" + CAPTURE, 1))
    try:
        project = str(source_path(checkout, TEST_PROJECT))
        run_locked(["dotnet", "build", project, "-c", "Release", "-f", "net10.0", "-m:2"], checkout, build_lock)
        run_locked(["dotnet", "test", project, "-c", "Release", "-f", "net10.0", "--no-build", "-m:2",
                    "--filter", "FullyQualifiedName~Xlsb&Category!=Performance"], checkout, build_lock,
                   env={**os.environ, "OFFICEIMO_XLSB_CORPUS": str(destination)})
    finally:
        reader.write_text(source)
    if not any(destination.iterdir()):
        raise ValueError("The Excel tests did not capture any native inputs")


def copy_fixtures(checkout, corpus):
    tracked = run(["git", "ls-files", "-z", "*.xlsb"], checkout, stdout=subprocess.PIPE).stdout
    if not tracked:
        raise ValueError("The baseline contains no tracked XLSB fixtures")
    for name in tracked.split("\0"):
        if not name:
            continue
        path = corpus / "fixtures" / name
        path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(checkout / name, path)


def project(checkout, corpus, output, driver, build_lock):
    driver.mkdir()
    for file in ("Program.cs", "ProjectCorpus.csproj"):
        shutil.copyfile(HERE / file, driver / file)
    run_locked(["dotnet", "build", str(driver / "ProjectCorpus.csproj"), "-c", "Release",
                "-f", "net10.0", "-m:2", f"-p:ExcelSourceRoot={checkout}"], checkout, build_lock)
    executable = driver / "bin/Release/net10.0/ProjectCorpus.dll"
    run_locked(["dotnet", str(executable), str(corpus), str(output)], checkout, build_lock)


def normalize_qualified_values(xml):
    # ElementTree expands element and attribute names. Preserve the meaning of
    # schema attributes whose values also name prefixes, including MC's prefix lists.
    scopes = [{"xml": "http://www.w3.org/XML/1998/namespace"}]
    declared = {}
    for event, node in xml:
        if event == "start-ns":
            prefix, uri = node
            declared[prefix] = uri
        elif event == "start":
            scope = {**scopes[-1], **declared}
            scopes.append(scope)
            declared.clear()
            attributes = [(MC + "Ignorable", True), (MC + "MustUnderstand", True),
                          (MC + "ProcessContent", False), (MC + "PreserveElements", False),
                          (MC + "PreserveAttributes", False), (XSI_TYPE, False)]
            if node.tag == MC + "Choice":
                attributes.append(("Requires", True))
            for name, prefix_list in attributes:
                if name not in node.attrib:
                    continue
                values = []
                for token in node.get(name).split():
                    if prefix_list:
                        values.append("{" + scope.get(token, "unbound:" + token) + "}")
                    else:
                        prefix, has_prefix, local = token.partition(":")
                        if not has_prefix:
                            prefix, local = "", prefix
                        values.append("{" + scope.get(prefix, "unbound:" + prefix if prefix else "") + "}" + local)
                node.set(name, " ".join(values))
        else:
            scopes.pop()
    return xml.root


def relationship_owner(name):
    if name == "_rels/.rels":
        return ""
    folder, leaf = posixpath.split(name)
    parent, rels = posixpath.split(folder)
    if rels == "_rels" and leaf.endswith(".rels"):
        return posixpath.join(parent, leaf[:-len(".rels")])
    return None


def resolved_target(owner, target):
    uri = urlsplit(target)
    if uri.scheme or uri.netloc or not uri.path:
        return uri
    path = uri.path if uri.path.startswith("/") else posixpath.join("/", posixpath.dirname(owner), uri.path)
    return uri._replace(path=posixpath.normpath(path))


def read_relationship_parts(archive):
    return {name: ET.fromstring(archive.read(name)) for name in archive.namelist()
            if relationship_owner(name) is not None}


def match_part_names(baseline_names, candidate_names, baseline_rels, candidate_rels):
    """Pair renamed XLSX parts by their OPC edges, without guessing among ambiguous targets."""
    def edges(parts):
        return {relationship_owner(name): root.findall(PACKAGE_REL) for name, root in parts.items()}

    left_edges, right_edges = edges(baseline_rels), edges(candidate_rels)
    left_files, right_files = set(baseline_names), set(candidate_names)
    aliases = {"": ""}
    paired = {""}
    queue = deque([("", "")])
    while queue:
        left_owner, right_owner = queue.popleft()
        available = list(right_edges.get(right_owner, []))
        for edge in left_edges.get(left_owner, []):
            if edge.get("TargetMode", "Internal") != "Internal":
                continue
            left_uri = resolved_target(left_owner, edge.get("Target", ""))
            left_path = left_uri.path.lstrip("/")
            if left_uri.scheme or left_uri.netloc or left_path not in left_files:
                continue
            matches = []
            for other in available:
                if other.get("Type") != edge.get("Type") or other.get("TargetMode", "Internal") != "Internal":
                    continue
                right_uri = resolved_target(right_owner, other.get("Target", ""))
                right_path = right_uri.path.lstrip("/")
                if (right_uri.scheme or right_uri.netloc or right_path not in right_files or left_uri.query != right_uri.query
                        or left_uri.fragment != right_uri.fragment):
                    continue
                if (right_path in aliases and aliases[right_path] == left_path
                        or right_path not in aliases and left_path not in paired):
                    matches.append((other, right_path))
            target_match = [item for item in matches if item[1] == left_path]
            id_match = [item for item in matches if item[0].get("Id") == edge.get("Id")]
            choices = target_match or id_match or matches
            if len(choices) != 1:
                continue
            other, right_path = choices[0]
            available.remove(other)
            if right_path not in aliases:
                aliases[right_path] = left_path
                paired.add(left_path)
                queue.append((left_path, right_path))

    for rels_name in candidate_rels:
        owner = relationship_owner(rels_name)
        translated = aliases.get(owner, owner)
        if translated != owner:
            folder, leaf = posixpath.split(translated)
            aliases[rels_name] = posixpath.join(folder, "_rels", leaf + ".rels")
    del aliases[""]
    return aliases


def stable_relationships(parts, aliases):
    """Map transient IDs to their relationship type, target and target mode for each owner."""
    ids = {}
    documents = {}
    for name, root in parts.items():
        owner = relationship_owner(name)
        owner_ids = ids[aliases.get(owner, owner)] = {}
        for relation in root.findall(PACKAGE_REL):
            target = relation.get("Target", "")
            mode = relation.get("TargetMode", "Internal")
            if mode == "Internal":
                uri = resolved_target(owner, target)
                physical = uri.path.lstrip("/")
                if not uri.scheme and not uri.netloc and physical in aliases:
                    uri = uri._replace(path="/" + aliases[physical])
                target = urlunsplit(uri)
                relation.set("Target", target)
                relation.attrib.pop("TargetMode", None)
            key = sha256(json.dumps([relation.get("Type"), mode, target]).encode("utf-8")).hexdigest()
            old_id = relation.get("Id")
            if not old_id or old_id in owner_ids:
                raise ValueError("Missing or duplicated relationship ID in " + name)
            owner_ids[old_id] = key
            relation.set("Id", key)
        documents[aliases.get(name, name)] = root
    return ids, documents


def remove_computed_dimension(root):
    """A worksheet can omit a dimension whose value is exactly the bounds of its cells."""
    if root.tag != SPREADSHEET + "worksheet":
        return
    dimensions = root.findall(SPREADSHEET + "dimension")
    if len(dimensions) != 1:
        return
    dimension = dimensions[0]
    if set(dimension.attrib) != {"ref"} or len(dimension) or dimension.text:
        return
    rows, columns = [], []

    def add_reference(text):
        match = CELL_REFERENCE.fullmatch(text)
        if match is None:
            return False
        column, row = match.groups()
        row = int(row)
        if row > 1_048_576 or len(column) == 3 and column > "XFD":
            return False
        rows.append(row)
        columns.append(column)
        return True

    def bounds():
        if not rows:
            return "A1"

        def order(col):
            return (len(col), col)

        first = f"{min(columns, key=order)}{min(rows)}"
        last = f"{max(columns, key=order)}{max(rows)}"
        return first if first == last else f"{first}:{last}"

    cells = root.findall(f"{SPREADSHEET}sheetData/{SPREADSHEET}row/{SPREADSHEET}c")
    if not all(add_reference(cell.get("r", "")) for cell in cells):
        return
    reference = dimension.get("ref")
    if reference != bounds():
        # BIFF12 can include merged cells in its used range. Both projections
        # must still contain the same merged ranges and cell grid.
        for merge in root.findall(f"{SPREADSHEET}mergeCells/{SPREADSHEET}mergeCell"):
            endpoints = merge.get("ref", "").split(":")
            if len(endpoints) not in (1, 2) or not all(add_reference(cell) for cell in endpoints):
                return
    if reference == bounds():
        root.remove(dimension)


def normalized_xml(data, part, ids, relationships, aliases):
    root = relationships.get(part)
    if root is None:
        root = normalize_qualified_values(ET.iterparse(BytesIO(data), events=("start-ns", "start", "end")))
        remove_computed_dimension(root)
        part_ids = ids.get(part)
        if part_ids:
            for node in root.iter():
                for attr, value in node.attrib.items():
                    if attr.startswith((OFFICE_REL, STRICT_OFFICE_REL)) or attr == VML_REL:
                        if value in part_ids:
                            node.set(attr, part_ids[value])
    if part == "docProps/core.xml":
        modified = root.find(CORE_MODIFIED)
        if modified is not None:
            modified.text = ""
    if part == "[Content_Types].xml":
        for content_type in root:
            part_name = content_type.get("PartName")
            if part_name and part_name.lstrip("/") in aliases:
                content_type.set("PartName", "/" + aliases[part_name.lstrip("/")])
    if part in relationships or part == "[Content_Types].xml":
        root[:] = sorted(root, key=lambda child: (child.tag, sorted(child.attrib.items())))
    return ET.canonicalize(ET.tostring(root, encoding="unicode"), rewrite_prefixes=True)


def has_dangling_content_types(archive):
    names = set(archive.namelist())
    root = ET.fromstring(archive.read("[Content_Types].xml"))
    return any(part.get("PartName", "").lstrip("/") not in names
               for part in root if part.tag.endswith("}Override"))


def compare_packages(left, right, allow_markup_equivalence, allow_part_rename=False):
    if left.read_bytes() == right.read_bytes():
        return "identical", []
    if not allow_markup_equivalence:
        return "different", ["Unchanged XLSB bytes differ"]
    with zipfile.ZipFile(left) as baseline, zipfile.ZipFile(right) as candidate:
        left_names = sorted(baseline.namelist())
        left_parts = read_relationship_parts(baseline)
        right_parts = read_relationship_parts(candidate)
        aliases = match_part_names(left_names, candidate.namelist(), left_parts, right_parts) if allow_part_rename else {}
        right_names = {aliases.get(name, name): name for name in candidate.namelist()}
        if len(right_names) != len(candidate.namelist()):
            return "different", ["Multiple candidate parts map to the same baseline part"]
        if left_names != sorted(right_names):
            return "different", [
                f"Baseline only: {sorted(set(left_names) - set(right_names))}",
                f"Candidate only: {sorted(set(right_names) - set(left_names))}",
            ]
        left_ids, left_relationships = stable_relationships(left_parts, {})
        right_ids, right_relationships = stable_relationships(right_parts, aliases)
        renamed = any(source != target for source, target in aliases.items())
        if renamed:
            try:
                if any(has_dangling_content_types(archive) for archive in (baseline, candidate)):
                    return "different", ["[Content_Types].xml has an override for a missing part"]
            except ET.ParseError as error:
                return "different", [f"[Content_Types].xml is malformed: {error}"]
        changed = []
        for part in left_names:
            before = baseline.read(part)
            after = candidate.read(right_names[part])
            has_relationship_ids = part in left_ids or part in right_ids
            if (before == after and not has_relationship_ids and part not in left_relationships
                    and not (renamed and part == "[Content_Types].xml")):
                continue
            if part.endswith((".xml", ".rels", ".vml")):
                try:
                    if normalized_xml(before, part, left_ids, left_relationships, {}) == normalized_xml(
                            after, part, right_ids, right_relationships, aliases):
                        continue
                except ET.ParseError:
                    pass
            elif before == after and left_ids.get(part) == right_ids.get(part):
                continue
            changed.append(part)
        return ("different", changed) if changed else ("equivalent", [])


def compare(output):
    baseline_dir, candidate_dir = output / "baseline", output / "candidate"
    baseline = json.loads((baseline_dir / "results.json").read_text())
    candidate = json.loads((candidate_dir / "results.json").read_text())
    if baseline.keys() != candidate.keys():
        raise ValueError("The revisions did not process the same inputs")
    results = {}
    counts = {}
    for name, before in baseline.items():
        results[name] = {}
        for key, baseline_error in before.items():
            candidate_error = candidate[name][key]
            if baseline_error or candidate_error:
                result = ("refused", []) if baseline_error == candidate_error else (
                    "different", [baseline_error, candidate_error])
            else:
                result = compare_packages(baseline_dir / f"{name}.{key.lower()}",
                                          candidate_dir / f"{name}.{key.lower()}",
                                          allow_markup_equivalence=key != "Xlsb",
                                          allow_part_rename=key == "Xlsx")
            status, details = result
            counts[status] = counts.get(status, 0) + 1
            results[name][key] = {"status": status, "differences": details, "baselineError": baseline_error}
    baseline_creations = json.loads((baseline_dir / "creations.json").read_text())
    candidate_creations = json.loads((candidate_dir / "creations.json").read_text())
    if baseline_creations.keys() != candidate_creations.keys():
        raise ValueError("The revisions did not create the same set of new workbooks")
    for name, path in baseline_creations.items():
        status, details = compare_packages(baseline_dir / path, candidate_dir / candidate_creations[name],
                                           allow_markup_equivalence=True)
        counts[status] = counts.get(status, 0) + 1
        results["generated/" + name] = {"CreatedXlsb": {"status": status, "differences": details}}
    (output / "comparison.json").write_text(json.dumps({"counts": counts, "results": results}, indent=2) + "\n")
    print(json.dumps({"inputs": len(baseline), "created": len(baseline_creations), "outputs": counts, "report": str(output / "comparison.json")}))
    return 1 if counts.get("different") else 0


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("baseline", help="Baseline Git revision, usually origin/master")
    parser.add_argument("candidate", help="Candidate Git revision")
    parser.add_argument("output", type=Path, help="New scratch directory for inputs, outputs and the difference report")
    parser.add_argument("--corpus", type=Path, help="Reuse fixtures and test outputs from an earlier run")
    parser.add_argument("--build-lock", type=lambda path: Path(path).expanduser().resolve(),
                        help="Serialize builds and tests through the machine's shared lockf path")
    parser.add_argument("--repository", type=Path, default=HERE.parents[2], help="Repository containing both revisions")
    args = parser.parse_args()
    root = args.repository.resolve()
    output = args.output.resolve()
    output.mkdir(parents=True)
    corpus = args.corpus.resolve() if args.corpus else output / "corpus"
    checkouts = []
    try:
        for label, ref in (("baseline", args.baseline), ("candidate", args.candidate)):
            checkout = output / f"source-{label}"
            run(["git", "worktree", "add", "--detach", "--quiet", str(checkout), ref], root)
            checkouts.append(checkout)
        if args.corpus:
            if any(not any((corpus / kind).rglob("*.xlsb")) for kind in ("fixtures", "test-outputs")):
                raise ValueError("The reused corpus must contain both fixtures and test-produced XLSB inputs")
        else:
            copy_fixtures(checkouts[0], corpus)
            capture_test_inputs(checkouts[0], corpus / "test-outputs", args.build_lock)
        for label, checkout in zip(("baseline", "candidate"), checkouts):
            project(checkout, corpus, output / label, output / f"driver-{label}", args.build_lock)
        return compare(output)
    finally:
        for checkout in reversed(checkouts):
            run(["git", "worktree", "remove", "--force", str(checkout)], root)


if __name__ == "__main__":
    raise SystemExit(main())
