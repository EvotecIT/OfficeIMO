#!/usr/bin/env python3
"""Reproduce the multi-member RAR29 wire evidence with pinned tools."""
import argparse
import itertools
import json
import os
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent
sys.path[:0] = [str(ROOT), str(ROOT.parent / "GeneralLz")]

from fixtures import FIXTURES, boundary_cases, carryover_control_cases, fresh_profile_cases, generate_native, observe_envelope
from independent_witnesses import replay as replay_independent
from observe import LibArchive, command_observations, describe, pinned_tools


BRIEF_SHA = "3664a3e9737bc6e77edaf8eb1371089ec289df649fcf67d44cff1a45ebf650ba"
RETAINED_PRIMARY = {
    "authored-method35-neighbor", "authored-ppm-neighbor", "authored-terminal-00-store-between",
    "authored-terminal-01-following-retained", "control-carryover-last", "control-carryover-recent",
    "control-carryover-window", "control-corrupt-ppm-neighbor", "control-neighbor-exttime-short",
    "control-neighbor-header-crc", "control-neighbor-packed-extent", "control-neighbor-solid-flag",
    "control-neighbor-split-flag", "control-supported-neighbor-data-crc", "native-default-time-64k",
    "native-defaults", "native-empty-store", "native-explicit-time-64k", "native-mixed", "native-nested",
    "native-solid-control",
}


def load_frozen(name, expected_hash):
    text = (ROOT / name).read_text(encoding="utf-8")
    if describe(text.encode("utf-8"))["sha256"] != expected_hash:
        raise ValueError(f"Frozen observations changed: {name}")
    return json.loads(text)


def check_brief():
    text = (ROOT / "V29-MULTI-NONSOLID-WIRE.md").read_text(encoding="utf-8")
    text = text.replace("../GeneralLz/V29-GENERAL-LZ-WIRE.md", "../OfficeIMO-rar-v29-lz/V29-GENERAL-LZ-WIRE.md")
    text = text.replace("(observations.json)", "(frozen-linux/observations.json)")
    text = text.replace("(../GeneralLz/evidence.json)", "(v29-general-evidence.json)")
    text = text.replace("(README.md)", "(QUALIFICATION.md)")
    if describe(text.encode("utf-8"))["sha256"] != BRIEF_SHA:
        raise ValueError("The portable wire brief differs from the frozen source")


def check_cases(actual, expected, label):
    if actual.keys() != expected.keys():
        raise ValueError(f"{label} case names differ")
    for name in sorted(expected):
        if actual[name] != expected[name]:
            sections = sorted(key for key in actual[name].keys() | expected[name].keys()
                              if actual[name].get(key) != expected[name].get(key))
            raise ValueError(f"{label} evidence differs for {name}: {', '.join(sections)}")


def check_retained(output, independent_names):
    directory = FIXTURES / "multi-nonsolid-v29"
    sources = {f"{case}.rar": output / case / "witness.rar" for case in RETAINED_PRIMARY}
    sources.update({f"independent-{case}.rar": output / "independent" / f"{case}.rar" for case in independent_names})
    if {path.name for path in directory.glob("*.rar")} != sources.keys():
        raise ValueError("Retained archive names differ from the replay set")
    for name, regenerated in sorted(sources.items()):
        if (directory / name).read_bytes() != regenerated.read_bytes():
            raise ValueError(f"Retained archive bytes differ: {name}")
    return len(sources)


def main():
    if sys.flags.optimize:
        raise ValueError("Run the replay without Python optimization")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--rar624", type=Path, required=True)
    parser.add_argument("--rar723", type=Path, required=True)
    parser.add_argument("--seven-zip", type=Path, required=True)
    parser.add_argument("--libarchive", type=Path, required=True)
    args = parser.parse_args()
    check_brief()
    expected = load_frozen("observations.json", "681192455c157738e37b4c61140b5695061025c9c1a6a06d03dd71ec03dbc94f")
    independent_expected = load_frozen("independent-observations.json", "4b57fa9397a6c2e66e72bfa9772475ce7c987bd6919e02474690e20da93505b0")
    if independent_expected["briefSha256"] != BRIEF_SHA:
        raise ValueError("Independent replay used a different wire brief")
    tools = pinned_tools(args)
    output = args.output.resolve()
    os.umask(0o077)
    output.mkdir()
    library = LibArchive(tools["libarchive"])
    result = {}
    cases = itertools.chain(generate_native(tools, output), fresh_profile_cases(), carryover_control_cases(), boundary_cases())
    for stem, data, members in cases:
        case = output / stem
        case.mkdir()
        archive = case / "witness.rar"
        archive.write_bytes(data)
        plaintexts = {}
        for name, plain in members.items():
            path = case / "plain" / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(plain)
            plaintexts[name] = describe(plain)
        row = {"archive": describe(data), "envelope": observe_envelope(data), "plaintext": plaintexts,
               "readers": command_observations(tools, archive, members)}
        row["readers"]["libarchive"] = library.observe(archive, members)
        result[stem] = row
    (output / "observations.json").write_text(json.dumps(result, sort_keys=True, indent=2) + "\n", encoding="utf-8")
    check_cases(result, expected, "Primary")
    independent = replay_independent(output / "independent", tools)
    (output / "independent" / "observations.json").write_text(
        json.dumps({"briefSha256": BRIEF_SHA, "cases": independent}, indent=2) + "\n", encoding="utf-8")
    check_cases(independent, independent_expected["cases"], "Independent")
    retained = check_retained(output, independent)
    plaintexts = sum(len(row["plaintext"]) for row in result.values())
    print(f"Replayed {len(result)} primary and {len(independent)} independent archives, "
          f"{plaintexts} primary plaintexts, all native observations and {retained} retained fixtures")


if __name__ == "__main__":
    main()
