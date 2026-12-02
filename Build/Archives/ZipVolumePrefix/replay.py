#!/usr/bin/env python3
"""Replay genuine split ZIPs, byte split ZIPs and passive-prefixed ZIPs."""
from pathlib import Path
import argparse
import json
import os
import shutil
import zipfile

from native import HERE, LARGE, LATE, SEVEN, ZIP, checked, pinned_bytes, require_checks, run
from wire import CENTRAL, EOCD, LOCAL, SPAN, observe, pack, sha, take

UNZIP = os.environ.get("OFFICEIMO_TEST_UNZIP", "unzip")
BSDTAR = os.environ.get("OFFICEIMO_TEST_BSDTAR") or shutil.which("bsdtar")
if BSDTAR is None and Path("/mnt/c/Windows/System32/tar.exe").is_file():
    BSDTAR = "/mnt/c/Windows/System32/tar.exe"


def list_true(cwd, archive):
    last = cwd / archive
    data = last.read_bytes()
    disk = take("H", data, data.rfind(EOCD) + 4)[0]
    return [cwd / f"{last.stem}.z{index:02}" for index in range(1, disk + 1)] + [last]


def list_byte(cwd):
    parts = sorted(cwd.glob("bytes.zip.[0-9][0-9][0-9]"))
    assert [int(part.suffix[1:]) for part in parts] == list(range(1, len(parts) + 1))
    return parts


def result(p, expected=None):
    return dict(exit=p.returncode, bytes=len(p.stdout), sha256=sha(p.stdout),
                matches=None if expected is None else p.stdout == expected,
                stdout_text=None if expected is not None else p.stdout.decode("utf-8", "replace"),
                stderr=p.stderr.decode("utf-8", "replace"))


def inject(data, pos, blob):
    return data[:pos] + blob + data[pos + len(blob):]


def invalid_order(source, label, order):
    cwd = HERE / label
    cwd.mkdir(exist_ok=True)
    for i, index in enumerate(order):
        if index is not None:
            (cwd / source[i].name).write_bytes(source[index].read_bytes())
    # The last file uses its original name so each CLI resolves the bad set normally.
    return cwd, source[-1].name


def copy_resegmented(source, target, boundary, eocd, locator=None, zip64_end=None):
    joined = b"".join(part.read_bytes() for part in source)
    at = joined.rfind(EOCD)
    joined = inject(joined, at + 4, eocd)
    if locator is not None:
        joined = inject(joined, at - 16, locator)
    if zip64_end is not None:
        start = joined.rfind(b"PK\x06\x06")
        joined = inject(joined, start + 16, zip64_end)
    cwd = HERE / target
    cwd.mkdir(exist_ok=True)
    fixed = sum(part.stat().st_size for part in source[:-2])
    lengths = [part.stat().st_size for part in source[:-2]] + [boundary - fixed, len(joined) - boundary]
    assert all(n > 0 for n in lengths)
    offset = 0
    for part, count in zip(source, lengths):
        (cwd / part.name).write_bytes(joined[offset:offset + count])
        offset += count
    return cwd, source[-1].name


def crossing_cases(paused, stream, central):
    cwd = paused[-1].parent
    descriptor = observe(paused, "true")["archives"][0]["members"][0]["descriptor"]
    assert descriptor["signed"] and descriptor["width"] == 32
    at = sum(part.stat().st_size for part in paused[:-1]) + descriptor["zip"][1]
    central_size = take("I", paused[-1].read_bytes(), len(paused[-1].read_bytes()) - 10)[0]
    crossed = {}
    crossed["descriptor-cross"] = copy_resegmented(paused, "descriptor-cross", at + 8,
                                                    pack("4H2I", 4, 4, 1, 1, central_size, 8))
    # Move the boundary past the central header, so the ZIP64 record starts on disk 3.
    last_base = sum(part.stat().st_size for part in stream[:-1])
    tail = stream[-1].read_bytes()
    z64 = last_base + tail.rfind(b"PK\x06\x06")
    cd_offset = last_base + take("I", tail, len(tail) - 6)[0]
    cd_size = take("I", tail, len(tail) - 10)[0]
    volume_base = sum(part.stat().st_size for part in stream[:-2])
    for label, cut in (("zip64-record-on-prior-disk", z64 + 56), ("zip64-record-cross", z64 + 20)):
        adjusted_cd = cd_offset - volume_base
        classic = pack("4H2I", 4, 3, 0, 1, cd_size, adjusted_cd)
        locator = pack("IQI", 3, z64 - volume_base, 5)
        zdata = pack("2I4Q", 3, 3, 1, 1, cd_size, adjusted_cd)
        crossed[label] = copy_resegmented(stream, label, cut, classic, locator, zdata)
    # The central directory can span, but the APPNOTE split profile forbids splitting an individual header.
    end = central[-1].read_bytes()
    eocd = take("4H2I", end, len(end) - 18)
    cut = sum(part.stat().st_size for part in central[:-1]) + 13
    crossed["central-record-cross-control"] = copy_resegmented(
        central, "central-record-cross-control", cut, pack("4H2I", eocd[0], eocd[1], eocd[2] - 1, *eocd[3:]))
    return crossed


def prefix_cases():
    cwd = HERE / "prefix"
    base = (cwd / "plain.zip").read_bytes()
    adjusted = (cwd / "adjusted-offsets.zip").read_bytes()
    deceptive = bytearray(b"MZ" + bytes(191))
    deceptive[8:12] = LOCAL
    deceptive[20:24] = CENTRAL
    deceptive[40:44] = EOCD
    deceptive[66:70] = SPAN
    # Inert prefix with signatures which are all independent of the actual ZIP envelope.
    (cwd / "decoy-prefix.zip").write_bytes(deceptive + base)
    central_position = adjusted.rfind(CENTRAL)
    (cwd / "mixed-offset-control.zip").write_bytes(inject(adjusted, central_position + 42, pack("I", 0)))
    # An invalid final EOCD-looking record, embedded in a valid EOCD comment.
    def comment(contents):
        return base[:-2] + pack("H", len(contents)) + contents
    malformed = EOCD + pack("4H2IH", 5, 0, 0, 0, 0, 0, 0)
    plausible = EOCD + pack("4H2IH", 0, 0, 0, 0, 0, 0, 0)
    (cwd / "invalid-decoy-in-comment.zip").write_bytes(comment(malformed))
    (cwd / "ambiguous-decoy-in-comment.zip").write_bytes(comment(plausible))
    (cwd / "maximum-comment.zip").write_bytes(comment(bytes(65535)))
    return sorted(cwd.glob("*.zip"))


def oracle_case(cwd, archive, expected, test_cases=True):
    # All archive names go only to readers. Executable prefix bytes are never invoked.
    summary = {"seven_test": result(run(SEVEN, "t", archive, cwd=cwd)),
               "unzip_test": result(run(UNZIP, "-t", archive, cwd=cwd))}
    if BSDTAR:
        summary["bsdtar_list"] = result(run(BSDTAR, "-tf", archive, cwd=cwd))
    members = {}
    for name, plain in expected.items():
        # A leading hyphen has option meaning in several CLIs. The exact one-entry stdin ZIP can be read as a whole.
        names = [] if name == "-" else [name]
        row = dict(seven=result(run(SEVEN, "x", "-so", archive, *names, cwd=cwd), plain),
                   unzip=result(run(UNZIP, "-p", archive, *names, cwd=cwd), plain))
        if BSDTAR:
            row["bsdtar"] = result(run(BSDTAR, "-xOf", archive, *names, cwd=cwd), plain)
        members[name] = row
    summary["members"] = members
    return summary


def normalized(parts, layout, expected):
    target = HERE / "normalized"
    target.mkdir(exist_ok=True)
    label = parts[-1].parent.name
    vendor_output = target / (label + "-vendor.zip")
    vendor_output.unlink(missing_ok=True)
    vendor = run(ZIP, parts[-1].name, "-s", "0", "--out", str(vendor_output), cwd=parts[-1].parent)
    report = {"zip_normalize": result(vendor)}
    if vendor.returncode == 0:
        report["vendor_layout"] = observe([vendor_output], "single")
        report["vendor_unzip_test"] = result(run(UNZIP, "-t", vendor_output.name, cwd=target))
    native = bytearray(b"".join(part.read_bytes() for part in parts))
    bases = [item["base"] for item in layout["parts"]]
    record = layout["archives"][0]
    assert record["eocd"]["comment"] == 0
    base = 4 if native[:4] == SPAN else 0
    for member in record["members"]:
        disk, offset = member["central"]["zip"]
        at = bases[disk] + offset
        assert member["central_zip64"] is None
        native[at + 34:at + 36] = pack("H", 0)
        absolute = bases[member["local_disk"]] + member["local_relative"]
        native[at + 42:at + 46] = pack("I", absolute - base)
    central = record["zip64"] or record["eocd"]
    directory = bases[central["central_disk"]] + central["directory_offset"]
    size = central["directory_size"]
    count = central["entries"]
    output = target / (label + "-offset-rebased.zip")
    output.write_bytes(native[base:directory + size] + EOCD +
                       pack("4H2IH", 0, 0, count, count, size, directory - base, 0))
    with zipfile.ZipFile(output) as decoded:
        assert all(decoded.read(name) == expected[name] for name in expected)
    report.update(layout=observe([output], "single"), output_sha256=sha(output.read_bytes()),
                  extraction=oracle_case(target, output.name, expected))
    assert report["extraction"]["unzip_test"]["exit"] == 0
    assert all(row["unzip"]["exit"] == 0 and row["unzip"]["matches"]
               for row in report["extraction"]["members"].values())
    return report


def cases():
    sources = {}
    for category, name in (("native-classic", "classic.zip"), ("native-stream", "stream.zip"),
                           ("native-paused", "paused.zip"), ("native-central", "central.zip")):
        sources[category] = list_true(HERE / category, name)
    simple = {"large.bin": LARGE, "late.bin": LATE}
    many = {f"entry-{index:04}-" + "L" * 165: b"" for index in (0, 230, 399)}
    expected = {"native-classic": simple, "native-stream": {"-": LARGE},
                "native-paused": {"large.bin": LARGE}, "native-central": many}
    report = {}
    for key, parts in sources.items():
        cwd, archive = parts[-1].parent, parts[-1].name
        layout = observe(parts, "true")
        assert len(layout["archives"]) == 1, (key, layout["eocd_candidates"])
        consumers = oracle_case(cwd, archive, expected[key])
        assert consumers["seven_test"]["exit"] == 0
        assert all(m["seven"]["exit"] == 0 and m["seven"]["matches"] for m in consumers["members"].values())
        report[key] = dict(layout=layout, consumers=consumers, normalized=normalized(parts, layout, expected[key]))

    regular = sources["native-classic"]
    parts = list_byte(HERE / "native-byte")
    layout = observe(parts, "byte")
    assert len(layout["archives"]) == 1
    consumers = oracle_case(parts[0].parent, parts[0].name, simple)
    assert consumers["seven_test"]["exit"] == 0
    assert all(m["seven"]["exit"] == 0 and m["seven"]["matches"] for m in consumers["members"].values())
    joined = HERE / "normalized" / "byte-joined.zip"
    joined.write_bytes(b"".join(p.read_bytes() for p in parts))
    joined_proof = oracle_case(joined.parent, joined.name, simple)
    assert joined_proof["unzip_test"]["exit"] == 0
    report["native-byte-split"] = dict(layout=layout, consumers=consumers, joined=joined_proof)
    report["entrypoints"] = {}
    for physical in (regular[0], regular[1], parts[1]):
        tested = result(run(SEVEN, "t", physical.name, cwd=physical.parent))
        member = result(run(SEVEN, "x", "-so", physical.name, "large.bin", cwd=physical.parent), LARGE)
        assert member["matches"] == (physical in regular)
        report["entrypoints"][physical.name] = dict(test=tested, extraction=member)
    for label, order, original, first in (
        ("true-missing", [0, None, 2, 3, 4], regular, False),
        ("true-reordered", [0, 2, 1, 3, 4], regular, False),
        ("byte-missing", [0, None, 2, 3, 4], parts, True),
        ("byte-reordered", [0, 2, 1, 3, 4], parts, True),
    ):
        cwd, archive = invalid_order(original, label, order)
        if first:
            archive = original[0].name
        report[label] = oracle_case(cwd, archive, simple)
        assert report[label]["seven_test"]["exit"] != 0
    report["crossings"] = {}
    for key, (cwd, name) in crossing_cases(sources["native-paused"], sources["native-stream"],
                                           sources["native-central"]).items():
        parts = list_true(cwd, name)
        layout = observe(parts, "true")
        assert bool(layout["archives"]) == (key != "central-record-cross-control"), (key, layout["eocd_candidates"])
        raw = {"large.bin": LARGE} if key == "descriptor-cross" else (many if key.startswith("central") else {"-": LARGE})
        report["crossings"][key] = dict(layout=layout, consumers=oracle_case(cwd, name, raw))
    small = HERE / "native-classic" / "small.zip"
    report["single-with-split-marker"] = dict(layout=observe([small], "single"),
                                              consumers=oracle_case(small.parent, small.name, {"late.bin": LATE}))
    report["prefixes"] = {}
    for path in prefix_cases():
        layout = observe([path], "single")
        if path.name.startswith("mixed"):
            assert not layout["archives"]
        elif path.name.startswith("ambiguous"):
            assert len(layout["archives"]) == 2
        else:
            assert len(layout["archives"]) == 1, (path, layout["eocd_candidates"])
        report["prefixes"][path.name] = dict(layout=layout,
            consumers=oracle_case(path.parent, path.name, {"late.bin": LATE}))
    return report


def main():
    require_checks()
    if BSDTAR is None:
        raise ValueError("The pinned Windows tar executable is required")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    tools = {}
    versions = ((SEVEN, "7zz", ()), (ZIP, "zip", ("-v",)),
                (UNZIP, "unzip", ("-v",)), (BSDTAR, "tar.exe", ("--version",)))
    for cli, name, version in versions:
        digest = sha(pinned_bytes(cli, name))
        p = run(cli, *version)
        tools[cli] = dict(version=(p.stdout + p.stderr).decode("utf-8", "replace").strip().splitlines()[0],
                          sha256=digest)
    report = dict(tools=tools, sources=dict(large=dict(bytes=len(LARGE), sha256=sha(LARGE)),
                                           late=dict(bytes=len(LATE), sha256=sha(LATE))), cases=cases())
    data = json.dumps(report, indent=2, ensure_ascii=False) + "\n"
    if args.output:
        args.output.write_text(data, encoding="utf-8")
    else:
        print(data, end="")


if __name__ == "__main__":
    main()
