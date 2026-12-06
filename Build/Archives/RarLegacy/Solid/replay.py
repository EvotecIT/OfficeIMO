#!/usr/bin/env python3
"""Reproduce the solid RAR29 proof and verify the retained archive subset."""
import argparse
import itertools
import json
import os
from pathlib import Path
import sys

from solid_cases import boundary_cases, generate_native, group_cases, low_cases, store_cases, terminal_table_cases, wrapped_dictionary
from fixtures import observe_envelope
import independent_oracles
from independent_witnesses import build as independent_cases
from low_boundary import build as low_boundary_cases
from observe import LibArchive, command_observations, describe, pinned_tools


ROOT = Path(__file__).resolve().parent
FIXTURES = ROOT.parents[3] / "Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/solid-v29"
BRIEF_SHA = "462419e1677a8b4844c4a7616b757443f07c068705e25d009f75e4d84062f1d8"
PRIMARY_SHA = "f84b203dcb101e9d5a4e5b0aeada62503984c6c43a9548f614197099ed90aa1f"
LOW_SHA = "bcddb5e7366683a85639d7fbeb63661fe218caa06153d5bb6d1d0b04bef5104f"
INDEPENDENT_SHA = "8b586c3ae2205d946df626a66bf725b82e0aa37abc7612cee2c8b49cead27ba1"

RETAINED_PRIMARY = {
    "native-s2-groups", "native-s-full", "native-s2-file-times", "native-store-interleaved", "native-store-leading",
    "authored-terminal-00-direct", "authored-terminal-01-new-base", "authored-terminal-01-new-delta",
    "authored-window-65536-across-boundary", "authored-new-table-low-resets", "control-first-data-crc",
    "control-dependent-data-crc", "control-opaque-store-data-crc", "control-dependent-extra-packed-byte",
    "control-dependent-trimmed-packed-byte", "control-next-group-stale-match-after-00", "control-orphan-solid",
    "control-clear-store-before-dependent", "control-valid-first-with-altered-history",
}


def canonical_text(name):
    return (ROOT / name).read_text(encoding="utf-8")


def verified_json(name, expected):
    value = canonical_text(name)
    if describe(value.encode("utf-8"))["sha256"] != expected:
        raise ValueError(f"Frozen observations changed: {name}")
    return json.loads(value)


def check_brief():
    text = canonical_text("V29-SOLID-WIRE.md")
    text = text.replace("../GeneralLz/V29-GENERAL-LZ-WIRE.md", "../OfficeIMO-rar-v29-lz/V29-GENERAL-LZ-WIRE.md")
    text = text.replace("../MultiNonsolid/V29-MULTI-NONSOLID-WIRE.md", "../OfficeIMO-rar-v29-multi-nonsolid/V29-MULTI-NONSOLID-WIRE.md")
    text = text.replace("(README.md)", "(QUALIFICATION.md)")
    if describe(text.encode("utf-8"))["sha256"] != BRIEF_SHA:
        raise ValueError("The portable wire brief differs from the frozen source")


def write_json(path, report):
    path.write_text(json.dumps(report, sort_keys=True, indent=2) + "\n", encoding="utf-8")


def write_members(folder, members):
    folder.mkdir()
    for name, plain in members.items():
        (folder / name).write_bytes(plain)
    return {name: describe(plain) for name, plain in members.items()}


def observe_cases(cases, tools, output, library=None):
    output.mkdir()
    observations = {}
    for stem, data, members in cases:
        directory = output / stem
        directory.mkdir()
        archive = directory / "witness.rar"
        archive.write_bytes(data)
        sources = write_members(directory / "plain", members)
        readers = command_observations(tools, archive, members)
        row = {"archive": describe(data), "plaintext": sources, "readers": readers}
        if library is not None:
            row["envelope"] = observe_envelope(data)
            readers["libarchive"] = library.observe(archive, members)
        observations[stem] = row
    write_json(output / "observations.json", observations)
    return observations


def observe_independent(output, tools):
    output.mkdir()
    programs = {"rar723": tools["rar723"], "7-Zip": tools["sevenZip"], "libarchive": tools["libarchive"]}
    cases, metadata = independent_cases()
    observed = {}
    for stem, data, expected, streams in cases:
        path = output / (stem + ".rar")
        path.write_bytes(data)
        write_members(output / stem, expected)
        report = independent_oracles.observe(path, expected, programs)
        report["packedSha256"] = [independent_oracles.digest(packed) for packed in streams]
        report["expectedPlaintext"] = [independent_oracles.summarize(value) for value in expected.values()]
        observed[stem] = report
    evidence = {"briefSha256": BRIEF_SHA, "cases": observed, **metadata}
    encoded = (json.dumps(evidence, indent=2) + "\n").encode("utf-8")
    (output / "observations.json").write_bytes(encoded)
    if describe(encoded)["sha256"] != INDEPENDENT_SHA:
        raise ValueError("The regenerated independent report differs from the original proof")
    return evidence


def check_cases(actual, expected, label):
    if actual.keys() != expected.keys():
        raise ValueError(f"{label} case names differ")
    for name in sorted(expected):
        if actual[name] != expected[name]:
            raise ValueError(f"{label} evidence differs for {name}")


def check_retained(output):
    sources = {f"{stem}.rar": output / "primary" / stem / "witness.rar" for stem in RETAINED_PRIMARY}
    for variant in ("direct", "store"):
        sources[f"authored-{variant}-low-remaining-9.rar"] = output / "low-boundary" / f"{variant}-remaining-9" / "witness.rar"
    sources["independent-direct-chain-next-reset-00.rar"] = output / "independent" / "direct-chain-next-reset-00.rar"
    if {path.name for path in FIXTURES.glob("*.rar")} != sources.keys():
        raise ValueError("Retained archive names differ from the replay set")
    for name, regenerated in sorted(sources.items()):
        if (FIXTURES / name).read_bytes() != regenerated.read_bytes():
            raise ValueError(f"Retained archive bytes differ: {name}")
    return len(sources)


def main():
    if sys.flags.optimize:
        raise ValueError("Run the replay without Python optimization")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path, help="new directory on a Linux filesystem")
    parser.add_argument("--rar624", type=Path, required=True)
    parser.add_argument("--rar723", type=Path, required=True)
    parser.add_argument("--seven-zip", type=Path, required=True)
    parser.add_argument("--libarchive", type=Path, required=True)
    args = parser.parse_args()
    check_brief()
    primary_expected = verified_json("observations.json", PRIMARY_SHA)
    low_expected = verified_json("low-boundary-observations.json", LOW_SHA)
    independent_expected = verified_json("independent-observations.json", INDEPENDENT_SHA)
    if independent_expected["briefSha256"] != BRIEF_SHA:
        raise ValueError("Independent replay used a different wire brief")
    tools = pinned_tools(args)
    output = args.output.resolve()
    os.umask(0o077)
    output.mkdir()

    primary_output = output / "primary"
    primary = itertools.chain(generate_native(tools, output), terminal_table_cases(), low_cases(), group_cases(),
                              boundary_cases(), (wrapped_dictionary(),), store_cases())
    primary_result = observe_cases(primary, tools, primary_output, library=LibArchive(tools["libarchive"]))
    check_cases(primary_result, primary_expected, "Primary")
    low_result = observe_cases(low_boundary_cases(), tools, output / "low-boundary")
    check_cases(low_result, low_expected, "Low boundary")
    independent = observe_independent(output / "independent", tools)
    check_cases(independent["cases"], independent_expected["cases"], "Independent")
    if independent != independent_expected:
        raise ValueError("Independent witness state or expected plaintext differs")
    retained = check_retained(output)
    print(f"Replayed {len(primary_result)} primary, {len(low_result)} low-count and {len(independent['cases'])} "
          f"independent archives with exact oracle outcomes and {retained} retained fixtures.")


if __name__ == "__main__":
    main()
