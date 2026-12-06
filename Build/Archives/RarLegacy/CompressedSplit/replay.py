#!/usr/bin/env python3
"""Replay native and authored RAR29 compressed-volume evidence without a vendor codec source."""
import argparse
import json
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import sys
import tempfile

from dataclasses import replace

from envelope import crc, observe_set, require, resegment, recheck, repair_footer, sha

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parents[3]
FIXTURES = REPO / "Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/split-compressed-v29"
OBSERVATIONS_SHA = "96fe9e5cf452a6ceb77c63d7d8f914a0949e6d9a3b4c07e908b5c591896efcda"
MANIFEST_SHA = "9335147cceda8ee5dd964b9e872465ed59323cb1f21758c92464d20b5972dc41"

sys.path.insert(0, str(ROOT.parent / "GeneralLz"))
from known_plaintext import KnownPlaintextTrace
from wire_witnesses import authored

TOOLS = {
    "rar624": "71ab9088d575e438d243672fcc6d36d2f9a39f5a8d4d26e998129cea12dbf682",
    "rar723": "56c3c4fd46faa7a9f52264d30cb96813e19ec7c4587d9f18424d7e909cf78555",
    "sevenZip": "f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5",
}
ENV = dict(os.environ, TZ="UTC", LC_ALL="C.UTF-8")
ENV.pop("RARINISWITCHES", None)


def payloads():
    import hashlib
    a = hashlib.shake_256(b"OfficeIMO legacy RAR compressed splits A").digest(19371)
    b = hashlib.shake_256(b"OfficeIMO legacy RAR compressed splits B").digest(24369)
    return {
        "A-FIRST.BIN": a + a + b[:1589] + a[:1001],
        "B-SECOND.BIN": b + b + a[:1123] + b[:503],
        "C-TAIL.BIN": (b"Independent selected legacy RAR tail.\n" * 17) + b"END",
    }


def run(tool, options, directory):
    result = subprocess.run([str(tool), *options], cwd=directory, env=ENV, stdin=subprocess.DEVNULL,
                            capture_output=True, timeout=15, check=False)
    require(len(result.stdout) < 262144, "unexpectedly large oracle result")
    return result


def produce(tool, destination, sources, volume_size=None, old=False, solid=False):
    mode = "-s" if solid else "-s-"
    switches = ["-cfg-", "-idq", "-ep", "-ds", "-ma4", "-m3", "-mc-", "-md64k", mode, "-ts-"]
    if volume_size is not None:
        switches.append(f"-v{volume_size}b")
    if old:
        switches.append("-vn")
    destination.mkdir()
    with tempfile.TemporaryDirectory(prefix="oi-rar29-split-producer-", dir="/tmp") as name:
        work = Path(name)
        for member, plain in sources.items():
            source = work / member
            source.write_bytes(plain)
            source.chmod(0o644)
            os.utime(source, (1577836800, 1577836800))
        result = run(tool, ["a", *switches, "set.rar", *sources], work)
        require(not result.returncode, f"producer exit {result.returncode}: {result.stderr!r}")
        candidates = list(work.glob("set.*"))
        if old:
            require(all(re.fullmatch(r"set[.](rar|r[0-9]{2})", path.name) for path in candidates), "old naming")
            candidates.sort(key=lambda path: "" if path.suffix == ".rar" else path.suffix)
            require([path.name for path in candidates] == ["set.rar", *[f"set.r{i:02}" for i in range(len(candidates)-1)]],
                    "noncontiguous old names")
        elif volume_size is not None:
            require(all(re.fullmatch(r"set[.]part[0-9]+[.]rar", path.name) for path in candidates), "new naming")
            candidates.sort(key=lambda path: int(path.name.split(".")[1][4:]))
            require([int(path.name.split(".")[1][4:]) for path in candidates] == list(range(1, len(candidates)+1)),
                    "noncontiguous new names")
            require(len({len(path.name) for path in candidates}) == 1, "inconsistent new naming width")
        else:
            require([path.name for path in candidates] == ["set.rar"], "unexpected standalone output")
        for path in candidates:
            shutil.copyfile(path, destination / path.name)
    return [destination / path.name for path in candidates]


def oracles(tools, path, sources):
    commands = {
        "rar723": (["lb", "-cfg-", "-p-", "-v", path.name], ["t", "-cfg-", "-idq", "-p-", path.name],
                   ["p", "-cfg-", "-idq", "-p-", path.name]),
        "sevenZip": (["l", "-slt", "-ba", path.name], ["t", "-y", "-bsp0", path.name],
                     ["x", "-so", "-y", "-bsp0", path.name]),
    }
    outcomes = {}
    for label, (listing, test, read) in commands.items():
        listed = run(tools[label], listing, path.parent)
        raw_names = listed.stdout.decode("utf-8", errors="replace").splitlines()
        if label == "sevenZip":
            raw_names = [line.removeprefix("Path = ") for line in raw_names if line.startswith("Path = ")]
        observed = {"listExit": listed.returncode, "inventory": list(dict.fromkeys(raw_names)), "listedParts": raw_names,
                    "testExit": run(tools[label], test, path.parent).returncode, "members": {}}
        for name, plain in sources.items():
            result = run(tools[label], [*read, name], path.parent)
            observed["members"][name] = {
                "exit": result.returncode, "exact": result.stdout == plain,
                "bytes": len(result.stdout), "sha256": sha(result.stdout),
            }
        outcomes[label] = observed
    return outcomes


def all_exact(outcomes, sources):
    return all(result["listExit"] == result["testExit"] == 0 and result["inventory"] == list(sources)
               and all(member["exit"] == 0 and member["exact"] for member in result["members"].values())
               for result in outcomes.values())


def trace(packed, plain, seams):
    walk = KnownPlaintextTrace(packed, plain)
    events = walk.trace()
    tables = [{"startBit": event["table_bit"], "endBit": event["body_bit"], "delta": event["delta"]}
              for event in events if "table_bit" in event]
    terminal = next(event for event in events if "terminal_bit" in event)
    cross = []
    for split in seams:
        position = split * 8
        matches = [list(token) for token in walk.tokens if token[0] < position < token[1]]
        cross.append({
            "byte": split, "huffmanCodes": matches,
            "insideTable": next((index for index, value in enumerate(tables)
                                 if value["startBit"] < position < value["endBit"]), None),
        })
    return {"tables": tables, "terminal": terminal, "physicalSeams": cross}, walk.tokens


def layout(paths, sources, mode, tools):
    volumes, chains = observe_set(paths, sources, mode)
    require(all(volume.parts[-1].after for volume in volumes[:-1]), "nonfinal volume without a pending split")
    members = {}
    for name, parts in chains.items():
        packed = b"".join(part.packed for part in parts)
        cuts = []
        cursor = 0
        for part in parts[:-1]:
            cursor += len(part.packed)
            cuts.append(cursor)
        member = {"packedSha256": sha(packed), "packedBytes": len(packed), "unpackedBytes": len(sources[name]),
                  "unpackedSha256": sha(sources[name]), "parts": [part.report() for part in parts],
                  "unpack": parts[0].version, "method": f"{parts[0].method:02x}", "dictionaryKiB": 64,
                  "host": parts[0].host, "attributes": f"{parts[0].attributes:08x}",
                  "dosTime": f"{parts[0].dos_time:08x}"}
        member["trace"], _ = trace(packed, sources[name], cuts)
        members[name] = member
    result = oracles(tools, paths[0], sources)
    require(all_exact(result, sources), f"{paths[0].parent.name}: native readers did not all return exact positives {result!r}")
    return volumes, chains, {"volumes": [volume.report() for volume in volumes], "members": members, "oracles": result}


def write_set(output, names, data):
    output.mkdir()
    paths = [output / name for name in names]
    for path, payload in zip(paths, data, strict=True):
        if payload is not None:
            path.write_bytes(payload)
    return paths


def independent_control(paths, sources, tools):
    invalid = None
    trace_errors = {}
    try:
        _, chains = observe_set(paths, sources, "new")
    except (OSError, ValueError) as error:
        invalid = str(error) if isinstance(error, ValueError) else type(error).__name__
    else:
        for name, parts in chains.items():
            body = b"".join(part.packed for part in parts)
            try:
                trace(body, sources[name], ())
            except (ValueError, AssertionError) as error:
                trace_errors[name] = str(error) or type(error).__name__
    return {"strictEnvelopeError": invalid, "knownPlaintextTraceErrors": trace_errors,
            "oracles": oracles(tools, paths[0], sources)}


def make_controls(root, native_paths, native_volumes, sources, tools, authored_paths, authored_volumes, authored_source):
    root.mkdir()
    observations = {}

    def control(name, paths, volumes, data_sources, change):
        data = [bytearray(path.read_bytes()) for path in paths]
        change(data, volumes)
        replacements = write_set(root / name, [path.name for path in paths], data)
        observations[name] = independent_control(replacements, data_sources, tools)

    def change_file_checksum(data, volumes):
        part = volumes[1].parts[0]
        data[1][part.header_at + 16] ^= 1
        recheck(data[1], part.header_at, part.data_at - part.header_at)
        repair_footer(data[1], volumes[1])

    def change_part_payload(data, volumes, repair_local_crc):
        part = volumes[1].parts[0]
        data[1][part.data_at] ^= 0x40
        if repair_local_crc:
            local = data[1][part.data_at:part.data_at + len(part.packed)]
            struct.pack_into("<I", data[1], part.header_at + 16, crc(local))
            recheck(data[1], part.header_at, part.data_at - part.header_at)
        repair_footer(data[1], volumes[1])

    def change_name(data, volumes):
        part = volumes[1].parts[0]
        data[1][part.header_at + 32] = ord("Z")
        recheck(data[1], part.header_at, part.data_at - part.header_at)
        repair_footer(data[1], volumes[1])

    def change_total(data, volumes):
        part = volumes[1].parts[0]
        struct.pack_into("<I", data[1], part.header_at + 11, part.unpacked + 1)
        recheck(data[1], part.header_at, part.data_at - part.header_at)
        repair_footer(data[1], volumes[1])

    def swap_middle(data, _):
        data[1], data[2] = data[2], data[1]

    def drop_middle(data, _):
        data[1] = None

    for name, change in (
        ("wrong-interim-crc", change_file_checksum),
        ("damaged-packed-part", lambda data, vols: change_part_payload(data, vols, False)),
        ("damaged-part-rechecked", lambda data, vols: change_part_payload(data, vols, True)),
        ("different-repeat-name", change_name),
        ("different-repeat-unpacked-size", change_total),
        ("missing-middle-volume", drop_middle),
        ("reversed-middle-volumes", swap_middle),
    ):
        control(name, native_paths, native_volumes, sources, change)
    control("later-table-seam-bit-rechecked", authored_paths, authored_volumes,
            {"PAYLOAD.BIN": authored_source},
            lambda data, vols: change_part_payload(data, vols, True))
    repaired = {"damaged-part-rechecked": "A-FIRST.BIN", "later-table-seam-bit-rechecked": "PAYLOAD.BIN"}
    for name, observation in observations.items():
        if name in repaired:
            member = repaired[name]
            require(observation["strictEnvelopeError"] is None and set(observation["knownPlaintextTraceErrors"]) == {member},
                    f"{name}: expected complete outer frame and invalid packed member")
            require(all(result["testExit"] != 0 and not result["members"][member]["exact"]
                        for result in observation["oracles"].values()), f"{name}: native readers did not reject mutation")
        else:
            require(observation["strictEnvelopeError"] is not None, f"{name}: strict observer accepted control")
    return observations


def pinned_json(path, digest):
    text = path.read_text(encoding="utf-8")
    require(sha(text.encode("utf-8")) == digest, f"frozen {path.name} has changed")
    return json.loads(text)


def verify_retained(root, cases, original_manifest, observations):
    profiles = {
        "native-new": "nativeNew", "native-old": "nativeOld",
        "authored-initial-and-match-seams": "authoredInitialAndMatch",
        "authored-retained-table-seam": "authoredRetainedTable",
    }
    require(set(cases["sets"]) == set(profiles), "retained positive case names differ")
    for folder, observation in profiles.items():
        report = observations[observation]
        ordered = [f"{folder}/{volume['name']}" for volume in report["volumes"]]
        members = [{"name": name, "length": value["unpackedBytes"], "sha256": value["unpackedSha256"]}
                   for name, value in report["members"].items()]
        require(cases["sets"][folder] == {"orderedVolumes": ordered, "members": members},
                f"retained positive case metadata differs: {folder}")
    return verify_fixture_archives(root, cases["archiveSha256"], original_manifest, excluded_directory="combined")


def verify_fixture_archives(root, expected, original_manifest, excluded_directory=None):
    retained = {path.relative_to(root).as_posix()
                for path in root.rglob("*")
                if path.is_file() and re.fullmatch(r"[.]rar|[.]r[0-9]{2}", path.suffix)
                and path.relative_to(root).parts[0] != excluded_directory}
    require(retained == set(expected), "retained fixture paths differ from the case index")
    for path, digest in expected.items():
        key = path if path.startswith("controls/") else "corpus/" + path
        require(original_manifest.get(key) == digest and sha((root / path).read_bytes()) == digest,
                f"retained archive hash mismatch: {path}")
    return len(expected)


def manifest(root):
    return {path.relative_to(root).as_posix(): sha(path.read_bytes())
            for path in sorted(root.rglob("*")) if path.is_file() and path.name != "manifest.json"}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--rar624", type=Path, required=True)
    parser.add_argument("--rar723", type=Path, required=True)
    parser.add_argument("--seven-zip", type=Path, required=True)
    parser.add_argument("--fixtures", type=Path, default=FIXTURES)
    args = parser.parse_args()
    require(not sys.flags.optimize, "run without Python optimization")
    tools = {name: path.resolve(strict=True) for name, path in (("rar624", args.rar624), ("rar723", args.rar723),
                                                               ("sevenZip", args.seven_zip))}
    require({name: sha(tool.read_bytes()) for name, tool in tools.items()} == TOOLS, "tool SHA-256 mismatch")
    retained = pinned_json(ROOT / "research-manifest.json", MANIFEST_SHA)
    expected_report = pinned_json(ROOT / "observations.json", OBSERVATIONS_SHA)
    case_index = json.loads((args.fixtures / "cases.json").read_text(encoding="utf-8"))
    retained_archives = verify_retained(args.fixtures, case_index, retained, expected_report)
    args.out.mkdir()
    corpus = args.out / "corpus"
    corpus.mkdir()
    plain = args.out / "plain"
    plain.mkdir()
    sources = payloads()
    for name, payload in sources.items():
        (plain / name).write_bytes(payload)
    native_new = produce(tools["rar624"], corpus / "native-new", sources, 8192)
    native_old = produce(tools["rar624"], corpus / "native-old", sources, 12289, old=True)
    standalone_native = produce(tools["rar624"], corpus / "native-standalone", sources)
    new_volumes, new_chains, new_result = layout(native_new, sources, "new", tools)
    _, old_chains, old_result = layout(native_old, sources, "old", tools)
    require(all_exact(oracles(tools, standalone_native[0], sources), sources), "standalone compare failed")

    baseline = standalone_native[0].read_bytes()
    offset = 20
    unpacked_validations = {}
    for name, first_parts in new_chains.items():
        size = struct.unpack_from("<H", baseline, offset + 5)[0]
        packed = struct.unpack_from("<I", baseline, offset + 7)[0]
        reference = baseline[offset + size:offset + size + packed]
        require(b"".join(part.packed for part in first_parts) == reference ==
                b"".join(part.packed for part in old_chains[name]), f"{name}: packed differs between native layouts")
        unpacked_validations[name] = {"bytes": len(reference), "sha256": sha(reference)}
        offset += size + packed

    name = "A-FIRST.BIN"
    parts = new_chains[name]
    body = b"".join(part.packed for part in parts)
    summary, tokens = trace(body, sources[name], ())
    match_cut = next(start // 8 + 1 for start, stop, kind, code in tokens
                     if kind == "main" and 258 <= code <= 298 and start < (start // 8 + 1) * 8 < stop)
    initial_cut = 2
    require(initial_cut * 8 < summary["tables"][0]["endBit"] and match_cut > initial_cut, "authored seam targets")
    native_body_paths = write_set(corpus / "authored-initial-and-match-seams", [f"set.part{i}.rar" for i in range(1, 4)],
                                  resegment(parts[0], body, sources[name], [initial_cut, match_cut]))
    _, _, initial_result = layout(native_body_paths, {name: sources[name]}, "new", tools)

    _, authored_file, authored_source = next(item for item in authored() if item[0] == "authored-delta-repeat-17")
    authored_header = struct.unpack_from("<H", authored_file, 25)[0]
    authored_size = struct.unpack_from("<I", authored_file, 27)[0]
    authored_body = authored_file[20 + authored_header:20 + authored_header + authored_size]
    authored_part = replace(parts[0], name="PAYLOAD.BIN", unpacked=len(authored_source))
    later_summary, _ = trace(authored_body, authored_source, ())
    later_table = later_summary["tables"][1]
    require(later_table["delta"], "expected retained second table")
    later_cut = later_table["startBit"] // 8 + 1
    require(later_cut * 8 < later_table["endBit"], "retained table seam does not bisect table")
    later_paths = write_set(corpus / "authored-retained-table-seam", ["set.part1.rar", "set.part2.rar", "set.part3.rar"],
                            resegment(authored_part, authored_body, authored_source, [later_cut, later_cut + 2]))
    later_volumes, _, later_result = layout(later_paths, {"PAYLOAD.BIN": authored_source}, "new", tools)
    (plain / "PAYLOAD.BIN").write_bytes(authored_source)
    controls = make_controls(args.out / "controls", native_new, new_volumes,
                             sources, tools, later_paths, later_volumes, authored_source)
    results = {"tools": TOOLS, "sourceDefinitions": expected_report["sourceDefinitions"],
               "nativeNew": new_result, "nativeOld": old_result,
               "standalonePackedAgreement": unpacked_validations, "authoredInitialAndMatch": initial_result,
               "authoredRetainedTable": later_result, "controls": controls}
    require(results == expected_report, "regenerated wire or native observations differ")
    (args.out / "observations.json").write_text(json.dumps(results, indent=2) + "\n", encoding="utf-8")
    hashes = manifest(args.out)
    (args.out / "manifest.json").write_text(json.dumps(hashes, indent=2) + "\n", encoding="utf-8")
    require(hashes == retained, "regenerated artifact SHA-256 mismatch")
    print(f"{len(hashes)} regenerated artifact hashes and {retained_archives} retained archives verified. "
          f"{len(native_new)} new and {len(native_old)} old native volumes. "
          f"{len(initial_result['volumes']) + len(later_result['volumes'])} authored physical parts. "
          f"{len(controls)} controlled mutations.")


if __name__ == "__main__":
    main()
