#!/usr/bin/env python3
"""Verify the independently frozen legacy RAR29 solid and split interaction."""
import argparse
import importlib.util
import json
import os
from pathlib import Path
import shutil
import struct
import sys
import tempfile

ROOT = Path(__file__).resolve().parent
SPLIT = ROOT.parent
SOLID = SPLIT.parent / "Solid"
REPO = ROOT.parents[4]
FIXTURES = REPO / "Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/split-compressed-v29/combined"
OBSERVATIONS_SHA = "2620845c407c9c387f609caf1e0e2eba0e501550215f0a381e3fa255d5321296"
MANIFEST_SHA = "84df1cdb2d6af746832e9ab18e1bfee5161b5ce7cbbd195de3fef8b48a1a0303"
sys.path.insert(0, str(SPLIT))
from envelope import (MARKER, Part, block, crc, file_header, observe_set, recheck, repair_footer, require, sha)

spec = importlib.util.spec_from_file_location("split_replay", SPLIT / "replay.py")
split_replay = importlib.util.module_from_spec(spec)
spec.loader.exec_module(split_replay)


def native_reset(producer, destination, sources):
    destination.mkdir()
    with tempfile.TemporaryDirectory(prefix="oi-rar29-solid-reset-", dir="/tmp") as name:
        work = Path(name)
        for member, plain in sources.items():
            source = work / member
            source.write_bytes(plain)
            source.chmod(0o644)
            os.utime(source, (1577836800, 1577836800))
        result = split_replay.run(producer, ["a", "-cfg-", "-idq", "-ep", "-ds", "-ma4", "-m3", "-mc-",
                                                  "-md64k", "-s2", "-ts-", "-v8192b", "set.rar", *sources], work)
        require(not result.returncode, "native RAR29 group reset generation failed")
        names = [f"set.part{i:02}.rar" for i in range(1, 5)]
        require(sorted(path.name for path in work.glob("set.part*.rar")) == names, "native reset volume naming")
        for filename in names:
            shutil.copyfile(work / filename, destination / filename)
    return [destination / name for name in names]


def standalone_parts(raw, observe):
    index = observe(raw)
    require(index["mainFlags"] == 8 and index["mainBytes"] == 13 and index["endFlags"] == 0x4000
            and index["endBytes"] == 7 and index["trailingBytes"] == 0, "standalone comparison envelope")
    return [Part(0, row["headerAt"], row["dataAt"], row["fileFlags"], row["name"], row["unpacked"],
                 row["host"], int(row["crc32"], 16), int(row["stamp"], 16), row["version"], row["method"],
                 int(row["attributes"], 16), raw[row["dataAt"]:row["nextHeaderAt"]]) for row in index["records"]]


def exact_packed_comparison(chains, reference):
    require(tuple(chains) == tuple(part.name for part in reference), "different member order")
    matches = {}
    for part in reference:
        children = chains[part.name]
        payload = b"".join(child.packed for child in children)
        require(part.identity == children[0].identity and payload == part.packed
                and children[-1].crc_field == part.crc_field, f"{part.name}: standalone identity or packed body differs")
        matches[part.name] = sha(payload)
    return matches


def combined_observe(paths, sources, mode):
    volumes, chains = observe_set(paths, sources, mode, solid=True)
    require(all(volume.parts[-1].after for volume in volumes[:-1]), "nonfinal volume without a pending split")
    return volumes, chains


def trace_case(chains, sources, trace_type):
    result = {}
    previous = None
    history = b""
    for name, parts in chains.items():
        continued = bool(parts[0].flags & 16)
        if not continued:
            previous = None
            history = b""
        require(not continued or previous is not None, "solid member without group")
        packed = b"".join(part.packed for part in parts)
        current = trace_type(packed, history, sources[name], previous)
        events = current.trace()
        tables = [{"startBit": event["table_bit"], "endBit": event["body_bit"], "delta": event["delta"]}
                  for event in events if "table_bit" in event]
        from_history = next((event for event in events if "distance" in event and
                             event["output_offset"] - event["distance"] < len(history)), None)
        first_command = next((event for event in events if "main" in event), None)
        seams = []
        seam = 0
        for part in parts[:-1]:
            seam += len(part.packed)
            end_bit = seam * 8
            seams.append({
                "byte": seam, "codes": [list(token) for token in current.tokens if token[0] < end_bit < token[1]],
                "insideTable": next((index for index, table in enumerate(tables)
                                     if table["startBit"] < end_bit < table["endBit"]), None),
            })
        result[name] = {
            "solid": continued, "groupHistoryBytes": len(history), "firstPackedByte": f"{packed[0]:02x}",
            "priorFileSelector": previous.events[-1]["next_file_new_table"] if previous is not None else None,
            "directInPriorTable": bool(events[0].get("continuedOldTables")), "tables": tables,
            "firstMatch": first_command, "matchUsingPredecessor": from_history,
            "terminal": events[-1], "seams": seams,
        }
        history += sources[name]
        previous = current
    return result


def describe_case(paths, sources, mode, tools, trace_type, reference=None):
    volumes, chains = combined_observe(paths, sources, mode)
    outcomes = split_replay.oracles(tools, paths[0], sources)
    require(split_replay.all_exact(outcomes, sources), f"{paths[0].parent.name}: native selected output disagrees")
    trace = trace_case(chains, sources, trace_type)
    result = {
        "volumes": [volume.report() for volume in volumes],
        "members": {name: {
            "parts": [part.report() for part in parts], "packedBytes": sum(len(part.packed) for part in parts),
            "packedSha256": sha(b"".join(part.packed for part in parts)), "decodedSha256": sha(sources[name]),
            "decodedBytes": len(sources[name]),
            "trace": trace[name],
        } for name, parts in chains.items()},
        "oracles": outcomes,
    }
    if reference is not None:
        result["standalonePackedAgreement"] = exact_packed_comparison(chains, reference)
    return result


def authored_volumes(output, parts, sources, b_cut):
    first, dependent, reset = parts
    require(first.flags == reset.flags == 0x8000 and dependent.flags == 0x8010,
            "expected starter/continuation/reset")
    a_cut = len(first.packed) - 1
    require(a_cut > 0 and 0 < b_cut < len(dependent.packed), "authored seam outside payload")
    rows = (
        [(first, first.packed[:a_cut], False, True)],
        [(first, first.packed[a_cut:], True, False), (dependent, dependent.packed[:b_cut], False, True)],
        [(dependent, dependent.packed[b_cut:], True, False), (reset, reset.packed, False, False)],
    )
    blobs = []
    for index, volume in enumerate(rows):
        prefix = MARKER + block(0x73, 0x0119 if not index else 0x0019, bytes(6))
        for part, packed, before, after in volume:
            flags = part.flags | int(before) | (2 if after else 0)
            prefix += file_header(part, packed, crc(packed if after else sources[part.name]), flags) + packed
        blobs.append(prefix + block(0x7B, 0x400E if index == 2 else 0x400F,
                                    struct.pack("<IH", crc(prefix), index) + bytes(7)))
    return split_replay.write_set(output, [f"set.part{i}.rar" for i in range(1, 4)], blobs)


def negative(paths, sources, tools, trace_type):
    detected = None
    traced = None
    try:
        _, chains = combined_observe(paths, sources, "new")
    except (OSError, ValueError) as error:
        detected = str(error)
    else:
        try:
            trace_case(chains, sources, trace_type)
        except (ValueError, AssertionError) as error:
            traced = str(error) or type(error).__name__
    return {"strictEnvelopeError": detected, "knownPlaintextTraceError": traced,
            "oracles": split_replay.oracles(tools, paths[0], sources)}


def verify_retained(root, cases, original_manifest, observations):
    profiles = {
        "native-new": "nativeNew", "native-old": "nativeOld", "native-reset": "nativeReset",
        "direct-and-reset": "direct-and-reset", "delta-and-reset": "delta-and-reset",
        "last-byte-history": "last-byte-history",
    }
    require(set(cases["sets"]) == set(profiles), "retained positive case names differ")
    for folder, observation in profiles.items():
        report = observations[observation]
        ordered = [f"{folder}/{volume['name']}" for volume in report["volumes"]]
        members = [{"name": name, "length": value["decodedBytes"], "sha256": value["decodedSha256"]}
                   for name, value in report["members"].items()]
        require(cases["sets"][folder] == {"orderedVolumes": ordered, "members": members},
                f"retained positive case metadata differs: {folder}")
    return split_replay.verify_fixture_archives(root, cases["archiveSha256"], original_manifest)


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
    require({name: sha(tool.read_bytes()) for name, tool in tools.items()} == split_replay.TOOLS, "tool SHA-256 mismatch")
    frozen_hashes = split_replay.pinned_json(ROOT / "research-manifest.json", MANIFEST_SHA)
    expected_report = split_replay.pinned_json(ROOT / "observations.json", OBSERVATIONS_SHA)
    case_index = json.loads((args.fixtures / "cases.json").read_text(encoding="utf-8"))
    retained_archives = verify_retained(args.fixtures, case_index, frozen_hashes, expected_report["positive"])

    sys.path.insert(0, str(SOLID))
    from solid_cases import boundary_cases, group_cases, terminal_table_cases
    from known_plaintext import KnownPlaintextTrace
    from fixtures import observe_envelope
    from wire_witnesses import native_plaintext

    class CombinedTrace(KnownPlaintextTrace):
        def __init__(self, packed, earlier, current, previous):
            super().__init__(packed, earlier + current)
            self.previous = previous
            self.available = len(earlier)
            if previous is not None:
                self.lengths = previous.lengths.copy()
                self.books = previous.books
                self.recent = previous.recent.copy()
                self.last = previous.last
                self.low = previous.low
                self.low_runs = previous.low_runs

        def table(self, first=False):
            if first and self.previous is not None and not self.previous.events[-1]["next_file_new_table"]:
                self.events.append({"continuedOldTables": True, "outputOffset": self.available})
                return
            super().table(first=first and self.previous is None)

    args.out.mkdir()
    corpus, plain, controls = (args.out / name for name in ("corpus", "plain", "controls"))
    for directory in (corpus, plain, controls):
        directory.mkdir()
    sources = split_replay.payloads()
    continuous = split_replay.produce(tools["rar624"], corpus / "continuous-unsplit", sources, solid=True)
    new = split_replay.produce(tools["rar624"], corpus / "native-new", sources, 8192, solid=True)
    old = split_replay.produce(tools["rar624"], corpus / "native-old", sources, 12289, old=True, solid=True)

    for name, value in sources.items():
        (plain / name).write_bytes(value)
    unsplit_reference = standalone_parts(continuous[0].read_bytes(), observe_envelope)
    results = {name: describe_case(paths, sources, mode, tools, CombinedTrace, unsplit_reference)
               for name, paths, mode in (("nativeNew", new, "new"), ("nativeOld", old, "old"))}
    require(split_replay.all_exact(split_replay.oracles(tools, continuous[0], sources), sources), "unsplit oracle")
    first = results["nativeNew"]["members"]
    require(first["B-SECOND.BIN"]["trace"]["priorFileSelector"] == 1
            and first["B-SECOND.BIN"]["trace"]["matchUsingPredecessor"]["distance"] == 2590
            and first["C-TAIL.BIN"]["trace"]["directInPriorTable"], "native inheritance observations")

    reset_source = dict(native_plaintext())["native-retained-table-distance-8192"]
    reset_sources = dict.fromkeys(("A-FIRST.BIN", "B-NEXT.BIN", "C-RESET.BIN", "D-NEXT.BIN"), reset_source)
    (plain / "native-reset.bin").write_bytes(reset_source)
    reset = native_reset(tools["rar624"], corpus / "native-reset", reset_sources)
    standalone_reset = REPO / "Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/solid-v29/native-s2-groups.rar"
    source_key = "OfficeIMO-rar-v29-solid/frozen/native-s2-groups/witness.rar"
    require(sha(standalone_reset.read_bytes()) == expected_report["sourceDefinitions"][source_key],
            "retained standalone reset reference differs")
    reset_reference = standalone_parts(standalone_reset.read_bytes(), observe_envelope)
    results["nativeReset"] = describe_case(reset, reset_sources, "new", tools, CombinedTrace, reset_reference)
    reset_members = results["nativeReset"]["members"]
    require(reset_members["B-NEXT.BIN"]["trace"]["directInPriorTable"]
            and reset_members["B-NEXT.BIN"]["trace"]["matchUsingPredecessor"]["distance"] == len(reset_source)
            and reset_members["C-RESET.BIN"]["trace"]["groupHistoryBytes"] == 0
            and reset_members["D-NEXT.BIN"]["trace"]["directInPriorTable"], "native group reset observations")

    groups = {name: (raw, known) for name, raw, known in group_cases()}
    variants = {name: (raw, known) for name, raw, known in terminal_table_cases()}
    boundaries = {name: (raw, known) for name, raw, known in boundary_cases()}
    group_raw, group_plain = groups["authored-next-group-after-00"]
    reset_part = standalone_parts(group_raw, observe_envelope)[2]
    c_plain = {reset_part.name: group_plain[reset_part.name]}
    for case_name, cases, chosen, b_cut in (
        ("direct-and-reset", groups, "authored-next-group-after-00", 1),
        ("delta-and-reset", variants, "authored-terminal-01-new-delta", 2),
        ("last-byte-history", boundaries, "authored-final-byte-copy", 1),
    ):
        raw, known = cases[chosen]
        parts = standalone_parts(raw, observe_envelope)[:2] + [reset_part]
        known = {**known, **c_plain}
        folder = plain / case_name
        folder.mkdir()
        for filename, body in known.items():
            (folder / filename).write_bytes(body)
        paths = authored_volumes(corpus / case_name, parts, known, b_cut)
        results[case_name] = describe_case(paths, known, "new", tools, CombinedTrace)
        if case_name == "direct-and-reset":
            direct = results[case_name]["members"]["B-NEXT.BIN"]["trace"]
            require(direct["directInPriorTable"] and direct["matchUsingPredecessor"] is not None
                    and direct["seams"][0]["codes"], "direct continuation seam must cut an inherited Huffman code")
        if case_name == "delta-and-reset":
            delta = results[case_name]["members"]["B-NEXT.BIN"]["trace"]
            require(delta["tables"][0]["delta"] and delta["seams"][0]["insideTable"] == 0
                    and delta["matchUsingPredecessor"] is not None, "delta-table seam must keep predecessor history")
        if case_name == "last-byte-history":
            good_history_paths, good_history_sources = paths, known

    failures = {}
    for label, cases, chosen, cut in (
        ("wrong-table-selector-direct", variants, "authored-terminal-01-direct", 1),
        ("wrong-table-selector-delta", variants, "authored-terminal-00-new-delta", 2),
        ("changed-history-rechecked", boundaries, "control-valid-first-with-altered-history", 1),
    ):
        raw, known = cases[chosen]
        expected = {**known, **c_plain}
        paths = authored_volumes(controls / label, standalone_parts(raw, observe_envelope) + [reset_part], expected, cut)
        failures[label] = negative(paths, expected, tools, CombinedTrace)
        row = failures[label]
        require(row["strictEnvelopeError"] is None and row["knownPlaintextTraceError"], f"{label}: intended body failure")
        for result in row["oracles"].values():
            require(result["testExit"] != 0 and not result["members"]["B-NEXT.BIN"]["exact"],
                    f"{label}: intended dependent failure")
            require(result["members"][reset_part.name]["exact"] and result["members"][reset_part.name]["exit"] == 0,
                    f"{label}: next reset must remain independent")
            if label == "changed-history-rechecked":
                require(result["members"]["A-FIRST.BIN"]["exact"] and result["members"]["A-FIRST.BIN"]["exit"] == 0,
                        "changed predecessor should pass its own corrected CRC")

    volumes, _ = combined_observe(good_history_paths, good_history_sources, "new")
    data = [bytearray(path.read_bytes()) for path in good_history_paths]
    terminal = volumes[1].parts[0]
    data[1][terminal.header_at + 16] ^= 1
    recheck(data[1], terminal.header_at, terminal.data_at - terminal.header_at)
    repair_footer(data[1], volumes[1])
    paths = split_replay.write_set(controls / "predecessor-crc-contradiction", [p.name for p in good_history_paths], data)
    row = negative(paths, good_history_sources, tools, CombinedTrace)
    require(row["strictEnvelopeError"] and all(result["testExit"] != 0 and result["members"][reset_part.name]["exact"]
                                              for result in row["oracles"].values()), "bad predecessor CRC control")
    failures["predecessor-crc-contradiction"] = row

    volumes, _ = combined_observe(new, sources, "new")
    data = [bytearray(path.read_bytes()) for path in new]
    middle = volumes[3].parts[0]
    data[3][middle.header_at + 3] ^= 16
    recheck(data[3], middle.header_at, middle.data_at - middle.header_at)
    repair_footer(data[3], volumes[3])
    paths = split_replay.write_set(controls / "misstated-repeated-solid-bit", [path.name for path in new], data)
    row = negative(paths, sources, tools, CombinedTrace)
    require(row["strictEnvelopeError"] == "repeated member identity differs", "repeated solid bit was not cross-checked")
    failures["misstated-repeated-solid-bit"] = row
    observations = {"priorBriefs": expected_report["priorBriefs"],
                    "sourceDefinitions": expected_report["sourceDefinitions"], "tools": split_replay.TOOLS,
                    "positive": results, "controls": failures}
    require(observations == expected_report, "regenerated wire or native observations differ")
    (args.out / "observations.json").write_text(json.dumps(observations, indent=2) + "\n", encoding="utf-8")
    hashes = split_replay.manifest(args.out)
    (args.out / "manifest.json").write_text(json.dumps(hashes, indent=2) + "\n", encoding="utf-8")
    require(hashes == frozen_hashes, "regenerated artifact SHA-256 mismatch")
    print(f"{len(hashes)} regenerated artifact hashes and {retained_archives} retained archives verified. "
          f"{len(results)} positive sets and {len(failures)} controls.")


if __name__ == "__main__":
    main()
