"""Author differentiating RAR5 solid and physical split fixtures from published wire rules."""

from binascii import crc32
import json
import struct

from produce import b2sp, qualify_set, run

from wire_fixture_format import SIGNATURE, block, outer_header, sha, tables, vint
from wire_vectors import filter_marker


def file_record(name, packed, expected, *, method=3, solid=False, exponent=0, split=0,
                digest="crc", crc_change=0, known=True):
    label = name.encode("ascii")
    integrity_data = packed if split & 16 else expected
    checksum = struct.pack("<I", crc32(integrity_data) ^ crc_change) if digest in ("crc", "both") else b""
    extra = b"\x22\x02\x00" + b2sp(integrity_data) if digest in ("blake", "both") else b""
    outer_flags = split | (2 if packed else 0) | (1 if extra else 0)
    file_flags = (4 if checksum else 0) | (0 if known else 8)
    info = (method << 7) | (int(solid) << 6) | (exponent << 10)
    fields = bytearray([2, outer_flags])
    if extra:
        fields.extend(vint(len(extra)))
    if packed:
        fields.extend(vint(len(packed)))
    fields.extend(vint(file_flags))
    fields.extend(vint(len(expected)))
    fields.extend(b"\x20" + checksum)
    fields.extend(vint(info))
    fields.extend(b"\x01" + vint(len(label)) + label + extra)
    return outer_header(fields) + packed


def volume(records, *, solid=False, count=1, number=0):
    archive_flags = (4 if solid else 0) | (1 if count > 1 else 0) | (2 if number else 0)
    main = bytes([1, 0, archive_flags]) + (vint(number) if number else b"")
    end = bytes([5, 0, int(number + 1 < count)])
    return SIGNATURE + outer_header(main) + b"".join(records) + outer_header(end)


def copy(previous, distance, size):
    raw = bytearray(previous)
    for _ in range(size):
        raw.append(raw[-distance])
    return bytes(raw[len(previous):])


def solid_vectors():
    first = b"abcdef"
    prior = first + copy(first, 3, 2)
    old = tables([*first, ord("Z"), 257, 262], [2])

    def first_body(bits):
        bits.literal(first)
        bits.symbol("main", 262)
        bits.symbol("distance", 2)

    seed, seed_trace = block(old, first_body)
    head = file_record("a.bin", seed, prior)
    expected_start = {"a.bin": prior}
    fresh = tables([ord("Z"), 257])
    tail_output = copy(prior, 3, 2) + b"Z"

    def repeat_last(bits):
        bits.symbol("main", 257)
        bits.literal(b"Z")

    for disambiguator, vectors, fresh_flag in (("tables-and-state", old, False), ("state-with-new-tables", fresh, True)):
        tail, trace = block(vectors, repeat_last, fresh=fresh_flag)
        name = f"solid-{disambiguator}"
        expected = expected_start | {"z.bin": tail_output}
        continuation = file_record("z.bin", tail, tail_output, solid=True)
        yield name, [volume([head, continuation], solid=True)], expected, [seed_trace, trace], True
        if not fresh_flag:
            yield "missing-solid-predecessor", [volume([continuation], solid=True)], {"z.bin": tail_output}, [trace], False

    label = b"uvwxyz"
    tail, trace = block(old, repeat_last, fresh=False)
    store = file_record("b.bin", label, label, method=0, solid=True)
    for expectation, expected in (("skips", tail_output), ("incorporates", copy(prior + label, 3, 2) + b"Z")):
        actual = expected_start | {"b.bin": label, "z.bin": expected}
        next_file = file_record("z.bin", tail, expected, solid=True)
        yield f"stored-interleave-{expectation}", [volume([head, store, next_file], solid=True)], actual, [seed_trace, trace], False

    # An empty compressed middle member announces different tables. The last
    # member's lone literal would decode to different bytes with the old tables.
    empty_tables = tables(b"YZ")
    empty, empty_trace = block(empty_tables, lambda _: None)
    middle = file_record("b.bin", empty, b"", solid=True)
    z, z_trace = block(empty_tables, lambda bits: bits.literal(b"Z"), fresh=False)
    end_file = file_record("z.bin", z, b"Z", solid=True)
    yield "empty-installs-tables", [volume([head, middle, end_file], solid=True)], expected_start | {"b.bin": b"", "z.bin": b"Z"}, [seed_trace, empty_trace, z_trace], False

    # Three separate match distances and a distinct raw suffix allow the
    # successor to demonstrate preservation of index 2 across the member boundary.
    initial = b"abcdefghijklmnop"
    raw_end = initial
    vectors = tables([*initial, *b"XYZ", 262], [0, 1, 2])

    def with_recent(bits):
        bits.literal(initial)
        for slot in (0, 1, 2):
            bits.symbol("main", 262)
            bits.symbol("distance", slot)
        bits.literal(b"XYZ")

    for distance in (1, 2, 3):
        raw_end += copy(raw_end, distance, 2)
    raw_end += b"XYZ"
    newer, recent_trace = block(vectors, with_recent)
    continuations = tables([260], repeat=[0])

    def older_repeat(bits):
        bits.symbol("main", 260)
        bits.symbol("repeat", 0)

    reuse, reuse_trace = block(continuations, older_repeat)
    expected = copy(raw_end, 1, 2)
    assert expected != copy(raw_end, 2, 2) and expected != copy(raw_end, 3, 2)
    a = file_record("a.bin", newer, raw_end)
    z = file_record("z.bin", reuse, expected, solid=True)
    yield "carry-third-recent-distance", [volume([a, z], solid=True)], {"a.bin": raw_end, "z.bin": expected}, [recent_trace, reuse_trace], True

    # The first member transforms its own output. A later byte match must
    # still consult the unchanged raw dictionary entries.
    delta_raw = bytes([255, 254, 253, 252])
    delta_output = bytes([1, 3, 6, 10])
    delta_tables = tables([*delta_raw, 256])

    def delta(bits):
        filter_marker(bits, 0, 0, 4, channels=1)
        bits.literal(delta_raw)

    filtered, filter_trace = block(delta_tables, delta)
    a = file_record("a.bin", filtered, delta_output)
    match = tables([264], [3])

    def raw_match(bits):
        bits.symbol("main", 264)
        bits.symbol("distance", 3)

    later, later_trace = block(match, raw_match)
    z = file_record("z.bin", later, delta_raw, solid=True)
    yield "carry-raw-filter-history", [volume([a, z], solid=True)], {"a.bin": delta_output, "z.bin": delta_raw}, [filter_trace, later_trace], True

    # Nonzero predecessor size distinguishes member-relative from group-relative x86 positioning.
    x86_bytes = b"hdr\xe8\x20\x00\x00\x00"
    x86_output = b"hdr\xe8\x1c\x00\x00\x00"
    transform = tables([*x86_bytes, 256])

    def x86(bits):
        bits.literal(b"hdr")
        filter_marker(bits, 1, 0, 5)
        bits.literal(x86_bytes[3:])

    arm, arm_trace = block(transform, x86)
    z = file_record("z.bin", arm, x86_output, solid=True)
    yield "solid-filter-local-position", [volume([head, z], solid=True)], expected_start | {"z.bin": x86_output}, [seed_trace, arm_trace], True


def split_vectors():
    expected = b"Test-FRAME-split." * 12 + b"\n"
    vectors = tables(expected)
    single, trace = block(vectors, lambda bits: bits.literal(expected))
    header_width = len(bytes.fromhex(trace["header_hex"]))
    tokens = next(start for start, _, role, _ in trace["spans"] if role.startswith("main["))
    # Split between the flags/checksum, through encoded lengths, and between
    # two bytes spanned by a logical block's token stream.
    cuts = [0, 1, header_width + 1, header_width + tokens // 8 + 4, len(single)]
    assert cuts == sorted(set(cuts))
    n = len(cuts) - 1
    trace["physical_cuts"] = cuts[1:-1]
    trace["literal_section_begin_bit"] = tokens
    for digest, corrupt in (("both", False), ("crc", True)):
        volumes = []
        for i, (start, end) in enumerate(zip(cuts, cuts[1:])):
            split = (8 if i else 0) | (16 if i < n - 1 else 0)
            file = file_record("payload.bin", single[start:end], expected, split=split, digest=digest,
                               crc_change=int(corrupt and i == 1))
            volumes.append(volume([file], count=n, number=i))
        name = "split-through-header-tables-data" if not corrupt else "split-packed-crc-against-original"
        yield name, volumes, {"payload.bin": expected}, [trace], not corrupt


def optional_bsd(bsdtar, archive, name):
    if not bsdtar:
        return None
    import os
    import subprocess
    path = (subprocess.check_output(["wslpath", "-w", str(archive)], text=True).strip()
            if bsdtar.suffix == ".exe" and os.name != "nt" else archive)
    return run(bsdtar, "-xOf", path, name)


def outcome(call, expected):
    code, data, error = call
    return {"exit": code, "size": len(data), "sha256": sha(data), "exact": data == expected,
            "hex": data[:128].hex(), "error": error.decode(errors="replace").strip()}


def hard_wire(oracle, archive, name, expected, bsdtar, zip_bin):
    report = {"RAR": outcome(run(oracle, "p", "-cfg-", "-inul", "-p-", archive, name), expected)}
    if bsdtar:
        report["bsdtar"] = outcome(optional_bsd(bsdtar, archive, name), expected)
    if zip_bin:
        report["7-Zip"] = outcome(run(zip_bin, "x", "-so", "-bsp0", archive, name), expected)
    return report


def publish(name, volumes, expected, traces, ok, out, rar, bsdtar, seven_zip):
    folder = out / name
    folder.mkdir(parents=True, exist_ok=True)
    paths = []
    for index, data in enumerate(volumes, 1):
        target = folder / (f"{name}.rar" if len(volumes) == 1 else f"{name}.part{index}.rar")
        target.write_bytes(data)
        paths.append(target)
    result = {}
    for member, plain in expected.items():
        result[member] = {
            "hex": plain[:128].hex(), "size": len(plain), "sha256": sha(plain),
            "oracles": hard_wire(rar, paths[0], member, plain, bsdtar, seven_zip),
        }
    archive_tests = {"RAR": run(rar, "t", "-cfg-", "-p-", paths[0])[0]}
    if seven_zip:
        archive_tests["7-Zip"] = run(seven_zip, "t", "-bsp0", paths[0])[0]
    print(f"{out.name}/{name}: RAR archive test exit {archive_tests['RAR']}", flush=True)
    report = {"name": name, "canonical_positive": ok, "archive_tests": archive_tests, "members": result,
              "archives": [{"name": path.name, "sha256": sha(data), "size": len(data)}
                           for path, data in zip(paths, volumes)], "traces": traces}
    if ok:
        assert archive_tests["RAR"] == 0
        assert all(m["oracles"]["RAR"]["exit"] == 0 and m["oracles"]["RAR"]["exact"] for m in result.values())
        report["parsed_volumes"], report["logical"] = qualify_set(paths, expected)
    return report


def generate_authored(out, cases, rar, bsdtar, seven_zip):
    """Write authored archives and their observations into one evidence family."""
    out.mkdir()
    rows = [publish(*case, out, rar, bsdtar, seven_zip) for case in cases]
    (out / "manifest.json").write_text(json.dumps({"sets": rows}, indent=2) + "\n", encoding="utf-8")
