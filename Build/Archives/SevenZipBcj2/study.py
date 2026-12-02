"""Create inert BCJ2 probes and compare archive-tool behavior as a black box."""
import argparse
import collections
import hashlib
import itertools
import json
import lzma
import os
import random
import shlex
import struct
import subprocess
import zlib
from pathlib import Path


import container_tools as p


ROOT = Path(__file__).resolve().parent
BCJ2 = bytes.fromhex("0303011b")
MEMBER = "data.bin"
MASK32 = (1 << 32) - 1
CONTAINER_COMMANDS = []


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def tar_probe(tar, path, original):
    win = subprocess.run(["wslpath", "-w", str(path)], capture_output=True, check=True).stdout.decode().strip()
    args = [tar, "-xOf", win, MEMBER]
    r = subprocess.run(args, capture_output=True)
    CONTAINER_COMMANDS.append(f"{r.returncode}  {shlex.join(args)}")
    return dict(exit=r.returncode, matching=(r.stdout == original), output_length=len(r.stdout),
                output_sha256=p.sha(r.stdout), error=r.stderr.decode(errors="replace").strip())


def vendor_probe(z, path, original, success=None):
    test = p.run([z, "t", path.name], allowed=(0, 2))
    data = p.run([z, "x", "-so", path.name, MEMBER], allowed=(0, 2))
    if success is True:
        assert test.returncode == data.returncode == 0 and data.stdout == original, path
    elif success is False:
        assert test.returncode == data.returncode == 2, path
    report = (test.stdout + test.stderr).decode(errors="replace").strip().splitlines()
    return dict(exit=test.returncode, extraction_exit=data.returncode, matching=data.stdout == original,
                output_length=len(data.stdout), output_sha256=p.sha(data.stdout),
                error=[line for line in report if "ERROR" in line or "WARNING" in line or "Error" in line])


def observations(z, tar, path, original, success=None):
    report = vendor_probe(z, path, original, success)
    return dict(seven_zip=report, libarchive=tar_probe(tar, path, original), archive_sha256=digest(path),
                expected_sha256=p.sha(original))


def range_service(events, *, scale=11, shift=5, prior_mode="full", initial=None, cut="round-before"):
    """Encode the predicted lower arithmetic interval using an unbounded integer."""
    total = 1 << scale
    p0 = initial if initial is not None else total // 2
    estimate = collections.defaultdict(lambda: p0)
    lower = 0
    width = MASK32
    shifts = 0
    for event in events:
        lane = event["context"]
        if prior_mode == "all-shared":
            lane = "one"
        elif prior_mode == "call-shared" and lane[0] == "call":
            lane = ("call",)
        elif prior_mode == "call-nibble" and lane[0] == "call":
            lane = ("call", lane[1] & 15)
        elif prior_mode == "call-seven-bits" and lane[0] == "call":
            lane = ("call", lane[1] & 127)
        elif prior_mode == "jcc-per-opcode" and lane[0] == "jcc":
            lane = ("jcc", event["marker"])
        elif prior_mode == "jump-per-previous" and lane[0] == "jump":
            lane = ("jump", event["previous"])
        elif prior_mode == "jump-shares-jcc" and lane[0] == "jump":
            lane = ("jcc",)
        elif prior_mode == "call-jump-zero-share" and lane == ("call", 0):
            lane = ("jump",)
        probability = estimate[lane]
        boundary = (width >> scale) * probability if cut == "round-before" else (width * probability) >> scale
        if event["bit"] == 0:
            width = boundary
            estimate[lane] += (total - probability) >> shift
        else:
            lower += boundary
            width -= boundary
            estimate[lane] -= probability >> shift
        if width < (1 << 24):
            lower <<= 8
            width <<= 8
            shifts += 1
    return lower.to_bytes(5 + shifts, "big")


def fixture_inputs(original, converted, *, scan_inserted=True, previous_seed=0, incomplete_marker=True):
    """Build raw streams from authored original bytes and chosen converted offsets."""
    streams = [bytearray() for _ in range(3)]
    previous = previous_seed
    events = []
    seen = set()
    position = 0
    while position < len(original):
        byte = original[position]
        streams[0].append(byte)
        if byte == 0xe8:
            context, counter = ("call", previous), 1
        elif byte == 0xe9:
            context, counter = ("jump",), 2
        elif previous == 0x0f and 0x80 <= byte <= 0x8f:
            context, counter = ("jcc",), 2
        else:
            context = None
        prior = previous
        previous = byte
        if context is not None and (incomplete_marker or position + 5 <= len(original)):
            bit = position in converted
            events.append(dict(at=position, marker=byte, previous=prior, context=context, bit=int(bit)))
            if bit:
                assert position + 5 <= len(original)
                seen.add(position)
                relative = int.from_bytes(original[position + 1:position + 5], "little")
                target = (relative + position + 5) & MASK32
                streams[counter].extend(target.to_bytes(4, "big"))
                if scan_inserted:
                    previous = original[position + 4]
                position += 4
        position += 1
    assert seen == converted, (seen, converted)
    return [bytes(stream) for stream in streams], events


def archive_blob(streams, original, *, indices=(0, 1, 2, 3), properties=None, output_size=None,
                 in_count=4, out_count=1, member=MEMBER, raw_indices=None, separate=None, upstream=False):
    """Write a minimal single-BCJ2-coder archive using the published 7z envelope."""
    packed_streams = [streams[i] for i in indices]
    if upstream:
        assert indices == (0, 1, 2, 3)
        dictionary = {"id": lzma.FILTER_LZMA1, "dict_size": 4096, "lc": 3, "lp": 0, "pb": 2}
        compressed = [lzma.compress(s, format=lzma.FORMAT_RAW, filters=[dictionary]) for s in streams[:3]]
        packed_streams = [compressed[0], streams[3], compressed[1], compressed[2]]
    packed = b"".join(packed_streams)
    pack = bytes([6, 0, len(packed_streams), 9]) + b"".join(p.uint(len(x)) for x in packed_streams) + b"\0"
    coder = bytes([0x14 | (0x20 if properties is not None else 0)]) + BCJ2 + bytes([in_count, out_count])
    if properties is not None:
        coder += p.uint(len(properties)) + properties
    size = len(original) if output_size is None else output_size
    if upstream:
        lzma_descriptor = bytes.fromhex("23 03 01 01 05 5d 00 10 00 00")
        coder = lzma_descriptor * 3 + coder + bytes([5, 0, 4, 1, 3, 2, 2, 6, 1, 0])
        sizes = [len(streams[2]), len(streams[1]), len(streams[0]), size]
    else:
        coder += bytes(indices if raw_indices is None else raw_indices)
        sizes = [size]
    unpack = bytes([7, 11, 1, 0, 4 if upstream else 1]) + coder + bytes([12]) + b"".join(p.uint(x) for x in sizes) + b"\0"
    if separate is None:
        members = [(member, original)]
        counts = b""
    else:
        members = [("a.bin", original[:separate]), ("b.bin", original[separate:])]
        counts = bytes([13, 2, 9]) + p.uint(separate)
    crc = b"".join(struct.pack("<I", zlib.crc32(entry)) for _, entry in members)
    substream = bytes([8]) + counts + bytes([10, 1]) + crc + b"\0"
    name = b"\0" + b"".join(key.encode("utf-16le") + b"\0\0" for key, _ in members)
    files = bytes([5, len(members), 17]) + p.uint(len(name)) + name + b"\0"
    next_header = bytes([1, 4]) + pack + unpack + substream + b"\0" + files + b"\0"
    start = struct.pack("<QQI", len(packed), len(next_header), zlib.crc32(next_header))
    return bytes.fromhex("37 7a bc af 27 1c 00 04") + struct.pack("<I", zlib.crc32(start)) + start + packed + next_header


def read_native(path):
    header = p.inspect(path.read_bytes())
    folder, = header["folder_details"]
    assert folder["coders"][-1]["method"] == BCJ2.hex()
    packed = header.pop("packed")
    header["packed_hex"] = [s.hex() for s in packed]
    return packed, header


def native(z, tar, label, original, offsets, *, keep=True, options=("-m0=BCJ2",)):
    source = p.write(MEMBER, original)
    path = p.add(z, label + ".7z", list(options), [source.name])
    packed, folder = read_native(path)
    expected, events = fixture_inputs(original, offsets)
    streams = [*expected, range_service(events)]
    if list(options) == ["-m0=BCJ2"]:
        assert packed == streams, (label, folder, [x.hex() for x in streams], events)
    report = observations(z, tar, path, original, True)
    report["folder"] = folder
    report["event_count"] = len(events)
    report["predicted_service_sha256"] = p.sha(streams[-1])
    report["source_sha256"] = p.sha(original)
    if keep:
        p.write(label + ".bin", original)
    else:
        path.unlink()
    source.unlink()
    return report, streams, events


def layout_source(designs):
    original = bytearray()
    converted = set()
    for pre, op, bit in designs:
        original.extend(pre)
        if bit:
            converted.add(len(original) + len(op) - 1)
        original.extend(op)
        original.extend(bytes.fromhex("00000000") if bit else bytes.fromhex("51515151"))
        original.append(0x90)
    return bytes(original), converted


def service_fit(z, tar):
    designs = []
    for i in range(80):
        call_prior = (0x00, 0x90, 0x80, 0x10, 0xff, 0x7f)[i % 6]
        op = (b"\xe8", b"\xe9", bytes([0x0f, 0x80 + i % 16]))[i % 3]
        designs.append((bytes([call_prior]), op, (i % 7) in (0, 1, 4, 6)))
    # Separate long runs distinguish adaptive reduction for either decision.
    for i in range(40):
        designs.append((b"\x80", b"\xe8", i >= 20))
    original, offsets = layout_source(designs)
    result, streams, events = native(z, tar, "service-fit-vendor", original, offsets)
    alternatives = {
        "fixed-probability": {"shift": 32},
        "slower-adjustment": {"shift": 6},
        "faster-adjustment": {"shift": 4},
        "12-bit-model": {"scale": 12},
        "10-bit-model": {"scale": 10},
        "initial-1023": {"initial": 1023},
        "round-after-product": {"cut": "round-after"},
        **{ctx: {"prior_mode": ctx} for ctx in (
            "all-shared", "call-shared", "call-nibble", "call-seven-bits", "jcc-per-opcode",
            "jump-per-previous", "jump-shares-jcc", "call-jump-zero-share")},
    }
    ruled_out = {label: range_service(events, **options) != streams[3] for label, options in alternatives.items()}
    assert all(ruled_out.values())
    return dict(archive=result, rules_out=ruled_out, first_events=events[:15])


def held_out(z, tar):
    rng = random.Random(90798239)
    allowed = [x for x in range(256) if x not in (0xe8, 0xe9)]
    designs = []
    for i in range(1024):
        x = rng.randrange(18)
        op = b"\xe8" if x == 16 else b"\xe9" if x == 17 else bytes([0x0f, 0x80 + x])
        prefix = bytes([rng.choice(allowed), rng.choice(allowed)])
        # Avoid an accidental separate 0F 8? candidate during the guard.
        if prefix[0] == 0x0f and 0x80 <= prefix[1] <= 0x8f:
            prefix = b"\x90" + prefix[1:]
        designs.append((prefix, op, rng.randrange(8) in (0, 2, 4, 6, 7)))
    original, offsets = layout_source(designs)
    result, streams, events = native(z, tar, "service-holdout-vendor", original, offsets, keep=False)
    result["folder"].pop("header_hex", None)
    result["folder"].pop("packed_hex", None)
    return dict(archive=result, stream_lengths=list(map(len, streams)), seen_contexts=len({tuple(e["context"]) for e in events}))


def wrap_and_context_probe(z, tar):
    # The restored high byte 0F creates a Jcc at the next literal 81.
    # Restored bytes E8 and E9 inside a converted operand are data, and
    # the next CALL uses the restored high byte as its context.
    data = bytes.fromhex(
        "e8 11 e8 e9 0f 81 fa ff ff ff "
        "e9 11 22 33 44 e8 f2 ff ff ff "
        "90 e8 80 00 00 00 0f 8f 01 00 00 ff "
        "90 0f 80 12 34 56 78 90"
    )
    offsets = {0, 5, 10, 15, 21, 27}
    expected, events = fixture_inputs(data, offsets)
    service = range_service(events)
    streams = [*expected, service]
    p.write("decoder-context-wrap.bin", data)
    source = p.write("decoder-context-wrap.7z", archive_blob(streams, data))
    actual = observations(z, tar, source, data, True)
    # A nonzero high byte outside the selected signed 25-bit x86-BCJ
    # domain is legal here. Test whether a scanner uses restored context.
    alternate = fixture_inputs(data, offsets - {5}, scan_inserted=False)
    wrong = p.write("negative-stale-context.7z", archive_blob([*expected, range_service(alternate[1])], data))
    return dict(actual=actual, events=events, stream_hex=[s.hex() for s in streams],
                stale_context=observations(z, tar, wrong, data, False))


def terminal(z, tar):
    plain = b"\xe8\x00\x00\x00\x00\x90"
    expected, events = fixture_inputs(plain, {0})
    service = range_service(events)
    checks = [
        ("control", [*expected, service], {}, True),
        ("first-service-byte", [*expected, b"\x01" + service[1:]], {}, False),
        ("service-length-four", [*expected, service[:-1]], {}, False),
        ("code-all-ones", [*expected, b"\x00\xff\xff\xff\xff"], {}, False),
        ("nonzero-terminal-code", [*expected, service[:-1] + b"\x01"], {}, False),
        ("append-service-zero", [*expected, service + b"\0"], {}, None),
        ("append-service-ones", [*expected, service + b"\xff"], {}, None),
        ("append-main-byte", [expected[0] + b"\x90", *expected[1:], service], {}, None),
        ("call-side-short-three", [expected[0], expected[1][:-1], expected[2], service], {}, None),
        ("call-side-extra-word", [expected[0], expected[1] + b"\0" * 4, expected[2], service], {}, None),
        ("call-side-length-five", [expected[0], expected[1] + b"\0", expected[2], service], {}, None),
        ("call-side-wrong-lane", [expected[0], expected[2], expected[1], service], {}, None),
        ("declared-size-short", [*expected, service], {"output_size": len(plain) - 1}, None),
        ("declared-size-inside-target", [*expected, service], {"output_size": 3}, False),
        ("declared-size-long", [*expected, service], {"output_size": len(plain) + 1}, None),
        ("properties-empty", [*expected, service], {"properties": b""}, None),
        ("properties-four-zero", [*expected, service], {"properties": b"\0" * 4}, None),
        ("properties-one-zero", [*expected, service], {"properties": b"\0"}, None),
        ("permuted-indices", [*expected, service], {"indices": (3, 0, 2, 1)}, None),
        ("duplicate-index", [*expected, service], {"raw_indices": (0, 1, 1, 3)}, None),
        ("empty-service-with-no-branches", [b"\x90" * 6, b"", b"", b""], {}, False),
        ("zero-service-with-no-branches", [b"\x90" * 6, b"", b"", b"\0" * 5], {}, True),
    ]
    report = {}
    for name, streams, kwargs, outcome in checks:
        expected_plain = b"\x90" * 6 if name.endswith("with-no-branches") else plain
        if name in ("declared-size-short", "declared-size-inside-target"):
            expected_plain = expected_plain[:kwargs["output_size"]]
        path = p.write(f"terminal-{name}.7z", archive_blob(streams, expected_plain, **kwargs))
        report[name] = observations(z, tar, path, expected_plain, outcome)
    return report


def graph_oracles(z, tar):
    source = bytes.fromhex("90 e8 04 00 00 00 e9 fb ff ff ff 90 e8 13 57 42 23 0f 85 f8 ff ff ff 90 eb f8 90 e8 01 02 03")
    offsets = {1, 6, 18}
    report = {}
    for label, opts in (
        ("all-copy", ["-m0=BCJ2", "-m1=Copy", "-m2=Copy", "-m3=Copy", "-mb0:1", "-mb0s1:2", "-mb0s2:3"]),
        ("all-lzma", ["-m0=BCJ2", "-m1=LZMA:d=4k", "-m2=LZMA:d=4k", "-m3=LZMA:d=4k", "-mb0:1", "-mb0s1:2", "-mb0s2:3"]),
        ("lzma2-and-lzma", ["-mf=BCJ2", "-m0=LZMA2:d=4k"]),
        ("main-only-lzma2", ["-m0=BCJ2", "-m1=LZMA2:d=4k", "-mb0:1"]),
        ("service-only-lzma2", ["-m0=BCJ2", "-m1=LZMA2:d=4k", "-mb0s3:1"]),
    ):
        report[label], _, _ = native(z, tar, f"graph-{label}", source, offsets, options=opts)
    for name in ("terminal-control", "decoder-context-wrap", "service-fit-vendor"):
        path = p.FIXTURES / f"{name}.7z"
        streams, _ = read_native(path)
        raw = p.run([z, "x", "-so", path.name, MEMBER]).stdout
        member = p.write(f"independent-{name}.7z", archive_blob(streams, raw, upstream=True))
        report[name] = observations(z, tar, member, raw, True)
        if name == "decoder-context-wrap":
            bad = p.write("independent-nonzero-terminal.7z", archive_blob([*streams[:3], streams[3][:-1] + bytes([streams[3][-1] ^ 1])], raw, upstream=True))
            report["nonzero-terminal"] = observations(z, tar, bad, raw, False)
            extra = p.write("independent-extra-service.7z", archive_blob([*streams[:3], streams[3] + b"\0"], raw, upstream=True))
            report["extra-service"] = observations(z, tar, extra, raw, False)
    for label in ("all-copy", "all-lzma", "lzma2-and-lzma", "main-only-lzma2",
                  "terminal-control", "decoder-context-wrap", "service-fit-vendor"):
        assert report[label]["libarchive"]["matching"] and report[label]["libarchive"]["exit"] == 0
    return report


def tail_cases(z, tar):
    # Look for the smallest length at which including a terminal zero
    # provably changes emitted service, then ask 7zz to produce it.
    report = {}
    for label, suffix in (("call", b"\xe8"), ("jump", b"\xe9"), ("jcc", b"\x0f\x8a")):
        for n in range(1, 65):
            source, offsets = layout_source([(b"\x90", suffix, i % 2 == 0) for i in range(n)])
            original = source + suffix
            with_tail, yes = fixture_inputs(original, offsets)
            without_tail, no = fixture_inputs(original, offsets, incomplete_marker=False)
            assert with_tail == without_tail
            if range_service(yes) != range_service(no):
                result, streams, _ = native(z, tar, f"tail-{label}-vendor", original, offsets)
                assert streams[-1] == range_service(yes)
                report[label] = dict(prior_candidates=n, include_hex=range_service(yes).hex(),
                                     omit_hex=range_service(no).hex(), archive=result)
                bad = p.write(f"tail-{label}-omit-terminal-symbol.7z",
                              archive_blob([*streams[:3], range_service(no)], original))
                report[label]["omit"] = observations(z, tar, bad, original, success=False)
                assert report[label]["omit"]["seven_zip"]["matching"], label
                break
        else:
            raise AssertionError(f"Unable to distinguish trailing {label} decision")
    original = bytes.fromhex("e8 fb ff ff ff")
    report["last_main_convert"], _, _ = native(z, tar, "tail-last-main-converted-vendor", original, {0})
    return report


def native_policy(z, tar):
    report = {}
    original_size = 24
    for marker, site, target in itertools.product((b"\xe8", b"\xe9", b"\x0f\x83"), (2, 12), (-1, 0, 1, 23, 24, 25)):
        base = site + len(marker) + 4
        data = bytearray(b"\x90" * original_size)
        data[site:base] = marker + ((target - base) & MASK32).to_bytes(4, "little")
        path = p.write(MEMBER, data)
        name = f"policy-{marker.hex()}-{site}-{target}.7z"
        raw = p.add(z, name, ["-m0=BCJ2"], [path.name])
        streams, _ = read_native(raw)
        chosen = any(streams[1:3])
        events = fixture_inputs(data, {site + len(marker) - 1} if chosen else set())[1]
        assert streams[3] == range_service(events)
        report[name] = dict(start=site, target=target, file_size=original_size, converted=chosen, service=streams[3].hex())
        if target in (-1, 0, 24):
            p.assert_7z(z, raw, {path.name: data})
        else:
            raw.unlink()
        path.unlink()
    return report


def full_contexts(z, tar):
    original = bytearray()
    offsets = set()
    rng = random.Random(563)
    for lane in range(256):
        for phase in range(4):
            original.extend((0x90, lane, 0xe8))
            chosen = (phase % 2 == lane % 2) or (phase == 2 and rng.randrange(3) == 1)
            if chosen:
                offsets.add(len(original) - 1)
            original.extend(bytes.fromhex("00000000" if chosen else "51515151"))
    data = bytes(original)
    stream3, events = fixture_inputs(data, offsets)
    assert {e["context"][1] for e in events if e["context"][0] == "call"} == set(range(256))
    streams = [*stream3, range_service(events)]
    path = p.write("all-call-contexts.7z", archive_blob(streams, data, upstream=True))
    report = observations(z, tar, path, data, True)
    assert report["libarchive"]["matching"] and report["libarchive"]["exit"] == 0
    p.write("all-call-contexts.bin", data)
    report["events"] = len(events)
    report["streams"] = [dict(length=len(s), sha256=p.sha(s)) for s in streams]
    report["variants"] = {}
    for variant in ["call-shared", "call-nibble", "call-seven-bits", "call-jump-zero-share"]:
        altered = [*streams[:3], range_service(events, prior_mode=variant)]
        assert altered[3] != streams[3]
        wrong = p.write(f"negative-all-contexts-{variant}.7z", archive_blob(altered, data, upstream=True))
        report["variants"][variant] = observations(z, tar, wrong, data, False)
    return report


def initial_seed(z, tar):
    data = bytes.fromhex("e80000000000e85151515100e80000000000e85151515190")
    offsets = {0, 12}
    expected, choices = fixture_inputs(data, offsets)
    _, alternative = fixture_inputs(data, offsets, previous_seed=0xff)
    service = range_service(choices)
    other = range_service(alternative)
    assert other != service
    result = {}
    for label, decision_stream, valid in (("initial-context-zero", service, True), ("negative-initial-context-ff", other, False)):
        file = p.write(f"{label}.7z", archive_blob([*expected, decision_stream], data, upstream=True))
        result[label] = observations(z, tar, file, data, valid)
    return result


def section_limit(z):
    source = p.FIXTURES / MEMBER
    report = {}
    for section, rel in itertools.product((8, 9), (-10, -9, -8, -7, 7, 8, 9, 10)):
        data = bytearray(b"\x90" * 64)
        data[16:21] = b"\xe8" + (rel & MASK32).to_bytes(4, "little")
        p.write(MEMBER, data)
        option = f"-m0=BCJ2:d={section}b"
        file = p.add(z, "temporary-section.7z", [option], [source.name])
        packed, folder = read_native(file)
        assert folder["folder_details"][0]["coders"][0]["properties"] is None
        converted = bool(packed[1])
        expected, events = fixture_inputs(data, {16} if converted else set())
        assert packed == [*expected, range_service(events)]
        assert converted == (-section <= rel < section)
        report[f"{section}/{rel}"] = converted
    source.unlink()
    file.unlink()
    return report


def solid(z, tar):
    data = bytes.fromhex("90 e8 04 00 00 00 e9 fb ff ff ff 90 e8 13 57 42 23 0f 85 f8 ff ff ff 90 eb f8 90 e8 01 02 03")
    streams, events = fixture_inputs(data, {1, 6, 18})
    report = {}
    for split in (2, 3, 4, 5, 18, 19, 20):
        part = p.write(f"solid-split-{split}.7z", archive_blob([*streams, range_service(events)], data,
                                                              separate=split, upstream=True))
        p.assert_7z(z, part, {"a.bin": data[:split], "b.bin": data[split:]})
        assert p.run([z, "x", "-so", part.name]).stdout == data
        report[str(split)] = dict(sha256=digest(part), length=len(part.read_bytes()))
    return report


def folder_reset(z):
    plain = bytes.fromhex("e80000000000e85151515100e80000000000e85151515190")
    first = p.write("a.bin", plain)
    second = p.write("b.bin", plain)
    output = p.add(z, "separate-folder-reset.7z", ["-m0=BCJ2", "-ms=off"], [first.name, second.name])
    p.assert_7z(z, output, {first.name: plain, second.name: plain})
    folder = p.inspect(output.read_bytes())
    assert len(folder["folder_details"]) == 2
    expected, choices = fixture_inputs(plain, {0, 12})
    expected = [*expected, range_service(choices)]
    assert folder.pop("packed") == expected * 2
    first.unlink()
    second.unlink()
    return dict(sha256=digest(output), folder_count=2, each_folder=[s.hex() for s in expected], structure=folder)


def oracle_path(executable):
    return str(Path(executable).resolve()) if os.path.dirname(executable) else executable


def main():
    if not __debug__:
        raise SystemExit("The fixture replay requires validation assertions to be enabled.")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seven", default=p.Z_DEFAULT)
    parser.add_argument("--tar", required=True, help="Path to Windows bsdtar as seen by WSL")
    args = parser.parse_args()
    p.FIXTURES.mkdir(exist_ok=True)
    z, tar = oracle_path(args.seven), oracle_path(args.tar)
    print("Fitting service model", flush=True)
    one = bytes.fromhex("e80000000090")
    report = {"oracles": {"7zz": p.run([z, "i"]).stdout.decode().splitlines()[1],
                          "libarchive": p.run([tar, "--version"]).stdout.decode().strip()},
              "isolated_call": native(z, tar, "isolated-call-vendor", one, {0})[0],
              "fitting": service_fit(z, tar)}
    print("Validating independent and held-out streams", flush=True)
    report["holdout"] = held_out(z, tar)
    report["wrap_context"] = wrap_and_context_probe(z, tar)
    print("Measuring terminal and shape controls", flush=True)
    report["terminal"] = terminal(z, tar)
    report["graphs"] = graph_oracles(z, tar)
    report["tail"] = tail_cases(z, tar)
    report["native_policy"] = native_policy(z, tar)
    report["encoder_section"] = section_limit(z)
    report["contexts"] = full_contexts(z, tar)
    report["initial_context"] = initial_seed(z, tar)
    report["solid"] = solid(z, tar)
    report["non_solid_reset"] = folder_reset(z)
    (ROOT / "observations.json").write_text(json.dumps(report, indent=2) + "\n")
    (ROOT / "commands.txt").write_text("\n".join(p.COMMANDS + CONTAINER_COMMANDS) + "\n")
    (ROOT / "sha256.txt").write_text("".join(f"{digest(path)}  fixtures/{path.name}\n" for path in sorted(p.FIXTURES.iterdir()) if path.is_file()))
    print("BCJ2 service and terminal probes completed.", flush=True)


if __name__ == "__main__":
    main()
