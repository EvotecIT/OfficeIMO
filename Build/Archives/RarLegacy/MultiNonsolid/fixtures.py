"""Construct native and authored multi-member RAR29 experiments from inert data."""
import os
from pathlib import Path
import stat
import struct
import tempfile
import zlib

from observe import ROOT, describe, normal_name, run
from wire_witnesses import (BOOKS, MAIN, NEXT_FORMAT, RECENT, SENTINEL, block, copy, literals,
                           native_plaintext, normal, pack, pair_walk, state, table)


MARKER = b"Rar!\x1a\x07\0"
END = block(0x7B, 0x4000, b"")
FIRST = "A-FIRST.BIN"
MIDDLE = "B-MIDDLE.STO"
SECOND = "C-SECOND.BIN"
STAMP = 1577836800
TEXT = b"Legacy archive text mode as a separate producer control. The synthetic source is public.\n" * 1024
FIXTURES = ROOT.parents[3] / "Sources" / "OfficeIMO.Archives.Tests" / "Fixtures" / "IndependentRarLegacy"


def main_header(flags=0):
    return block(0x73, flags, bytes(6))


def member(name, plain, body=None, *, flags=0x8000, wrong_crc=False, extent_delta=0, method=None, extras=b""):
    name = name.encode("ascii")
    unpacked = len(plain)
    crc = zlib.crc32(plain) ^ int(wrong_crc)
    packed = plain if body is None else body
    version, normal_method = (20, 0x30) if body is None else (29, 0x33)
    method = normal_method if method is None else method
    fields = struct.pack("<IIBIIBBHI", len(packed) + extent_delta, unpacked, 3, crc, 0x50210000,
                         version, method, len(name), 0o100644) + name + extras
    return block(0x74, flags, fields) + packed


def join(*records, flags=0, end=END):
    return MARKER + main_header(flags) + b"".join(records) + end


def fields_at(data, offset):
    crc, kind, flags, length = struct.unpack_from("<HBHH", data, offset)
    stop = offset + length
    if length < 7 or stop > len(data):
        raise ValueError(f"Bad typed header length at {offset}")
    actual_crc = zlib.crc32(data[offset + 2:stop]) & 0xFFFF
    if actual_crc != crc:
        raise ValueError(f"Bad typed header CRC at {offset}")
    return kind, flags, stop


def observe_envelope(data):
    if not data.startswith(MARKER):
        raise ValueError("Unexpected archive marker")
    main_kind, main_flags, at = fields_at(data, len(MARKER))
    if main_kind != 0x73:
        raise ValueError("Missing main header")
    result = {"mainFlags": main_flags, "mainBytes": at - len(MARKER), "records": []}
    try:
        while at < len(data):
            kind, flags, header_end = fields_at(data, at)
            if kind == 0x7B:
                result.update(endAt=at, endFlags=flags, endBytes=header_end - at, trailingBytes=len(data) - header_end)
                return result
            if kind != 0x74:
                raise ValueError(f"Unqualified record type {kind:#x} at {at}")
            packed, plain, host, crc, stamp, version, method, name_length, attrs = struct.unpack_from("<IIBIIBBHI", data, at + 7)
            if flags & 0x0100:
                raise ValueError(f"Unqualified high sizes at {at}")
            name_end = at + 32 + name_length
            if name_end > header_end:
                raise ValueError(f"Name overruns file header at {at}")
            name = normal_name(data[at + 32:name_end].decode("ascii"))
            next_header = header_end + packed
            if next_header > len(data):
                raise ValueError(f"Packed extent overruns physical archive at {at}")
            result["records"].append({"name": name, "headerAt": at, "fileFlags": flags, "dataAt": header_end,
                                      "nextHeaderAt": next_header, "packed": packed, "unpacked": plain,
                                      "crc32": f"{crc:08x}", "host": host, "version": version, "method": method,
                                      "stamp": f"{stamp:08x}", "attributes": f"{attrs:08x}",
                                      "headerExtras": data[name_end:header_end].hex(),
                                      "packedSha256": describe(data[header_end:next_header])["sha256"],
                                      "firstPackedByte": data[header_end] if packed else None})
            at = next_header
        result["missingEnd"] = True
    except (ValueError, struct.error) as error:
        result["boundaryError"] = str(error)
    return result


def generate_native(tools, output):
    base = dict(native_plaintext())
    members = {FIRST: base["native-short-256"], MIDDLE: b"Store is decoded independently.\x00\x9b" * 3,
               SECOND: base["native-retained-table-distance-8192"]}
    cases = {
        "native-mixed": (("-md64k", "-mc-", "-s-", "-ts-"), False, False, STAMP, 0),
        "native-empty-store": (("-md64k", "-mc-", "-s-", "-ts-"), False, True, STAMP, 0),
        "native-default-time-64k": (("-md64k", "-mc-", "-s-"), False, False, STAMP + 1, 0),
        "native-explicit-time-64k": (("-md64k", "-mc-", "-s-", "-tsm+", "-tsc-", "-tsa-"), False, False, STAMP + 1, 123456700),
        "native-defaults": (("-s-",), False, False, STAMP, 0),
        "native-nested": (("-md64k", "-mc-", "-s-", "-ts-"), True, False, STAMP, 0),
        "native-solid-control": (("-md64k", "-mc-", "-s", "-ts-"), False, False, STAMP, 0),
    }
    for stem, (switches, nested, empty_store, stamp, fraction) in cases.items():
        with tempfile.TemporaryDirectory(prefix="officeimo-rar29-members-", dir=output) as temp:
            work = Path(temp)
            sources = members.copy()
            if empty_store:
                sources[MIDDLE] = b""
            if nested:
                container = work / "D-DOCS"
                container.mkdir()
                container.chmod(0o755)
                sources["D-DOCS/PAGE.BIN"] = base["native-new-and-recent"]
            timestamp = stamp * 10**9
            for name, plain in sources.items():
                source = work / name
                source.write_bytes(plain)
                source.chmod(0o644)
                os.utime(source, ns=(timestamp, timestamp + fraction))
                observed = source.stat()
                if stat.S_IMODE(observed.st_mode) != 0o644 or observed.st_mtime_ns != timestamp + fraction:
                    raise ValueError("Producer inputs require a Linux filesystem with POSIX modes and nanosecond mtime")
            if nested:
                os.utime(container, ns=(timestamp, timestamp + fraction))
            arguments = ["a", "-cfg-", "-idq", "-ma4", "-m3", "-msSTO", *switches, "native.rar"]
            arguments += [*members, "D-DOCS"] if nested else list(members)
            result = run(tools["rar624"], arguments, work)
            if result.returncode:
                raise ValueError(f"RAR producer failed ({stem}): {result.stderr!r}")
            yield stem, (work / "native.rar").read_bytes(), sources


def first_payload():
    history = pair_walk(32)
    events = [(normal(distance, 5), distance, 5) for distance in (51, 70, 91, 9)]
    return state(history, events)


def second_payload(retained=False):
    plain = bytearray(b"FRESH own member history.\x91")
    body = literals(plain, NEXT_FORMAT[0])
    command = normal(12, 5, main=NEXT_FORMAT[0])
    body += command + NEXT_FORMAT[0][258] + literals(SENTINEL, NEXT_FORMAT[0])
    copy(plain, 12, 5)
    copy(plain, 12, 5)
    baseline = BOOKS if retained else None
    head = table(NEXT_FORMAT, baseline)
    return pack(head + body + NEXT_FORMAT[0][256] + "01"), bytes(plain) + SENTINEL


def fresh_profile_cases():
    first_body, first = first_payload()
    middle = b"One exact stored member.\x00\xda"
    second_body, second = second_payload()
    reference = {FIRST: first, MIDDLE: middle, SECOND: second}
    for selector in ("00", "01"):
        first_record = member(FIRST, first, pack(table() + first_body + MAIN[256] + selector))
        for retained in (False, True):
            next_body, _ = second_payload(retained)
            stem = f"authored-terminal-{selector}-following-{'retained' if retained else 'fresh'}"
            yield stem, join(first_record, member(SECOND, second, next_body)), {FIRST: first, SECOND: second}
        yield f"authored-terminal-{selector}-store-between", join(first_record, member(MIDDLE, middle),
                                                                  member(SECOND, second, second_body)), reference


def carryover_control_cases():
    first_body, first = first_payload()
    first_record = member(FIRST, first, pack(table() + first_body + MAIN[256] + "00"))
    for variant, prefix, suspect, distance, length in (
        ("window", b"FRESH", normal(40, 5), 40, 5),
        ("last", pair_walk(8), MAIN[258], 9, 5),
        ("recent", pair_walk(8), MAIN[262] + RECENT[0], 51, 2),
    ):
        wrongly_inherited = bytearray(first + prefix)
        copy(wrongly_inherited, distance, length)
        second = bytes(wrongly_inherited[len(first):]) + SENTINEL
        tape = table() + literals(prefix) + suspect + literals(SENTINEL) + MAIN[256] + "01"
        yield f"control-carryover-{variant}", join(first_record, member(SECOND, second, pack(tape))), {FIRST: first, SECOND: second}


def ppm_payload():
    original = (FIXTURES / "literal-v29" / "forced-ppm.rar").read_bytes()
    if describe(original)["sha256"] != "ec6b36760d55c6abab2b2c2a3f4bb438528a8754cc724536722957216c8d6ae9":
        raise ValueError("Retained PPMd fixture mismatch")
    row, = observe_envelope(original)["records"]
    if row["fileFlags"] != 0x8000 or row["version"] != 29 or row["method"] != 0x33:
        raise ValueError("Retained PPMd neighbor header changed")
    if zlib.crc32(TEXT) != int(row["crc32"], 16) or len(TEXT) != row["unpacked"]:
        raise ValueError("Retained PPMd plaintext recipe differs")
    return original[row["dataAt"]:row["nextHeaderAt"]]


def boundary_cases():
    first_body, first = first_payload()
    first_record = member(FIRST, first, pack(table() + first_body + MAIN[256] + "00"))
    second_body, second = second_payload()
    second_record = member(SECOND, second, second_body)
    middle_name = "B-TEXT.BIN"
    middle_body = ppm_payload()
    middle = member(middle_name, TEXT, middle_body)
    sources = {FIRST: first, middle_name: TEXT, SECOND: second}
    yield "authored-ppm-neighbor", join(first_record, middle, second_record), sources
    last_sources = {FIRST: first, SECOND: second}
    yield "control-corrupt-ppm-neighbor", join(first_record,
                                                member(middle_name, TEXT, middle_body[:4]), second_record), sources
    yield "control-neighbor-data-crc", join(first_record,
                                            member(middle_name, TEXT, middle_body, wrong_crc=True), second_record), sources
    yield "control-supported-neighbor-data-crc", join(first_record,
                                                     member("B-LZ.BIN", second, second_body, wrong_crc=True), second_record), {
                                                         FIRST: first, "B-LZ.BIN": second, SECOND: second}
    yield "authored-method35-neighbor", join(first_record,
                                            member("B-HIGH.BIN", second, second_body, method=0x35), second_record), {
                                                FIRST: first, "B-HIGH.BIN": second, SECOND: second}
    yield "control-neighbor-exttime-short", join(first_record,
                                                member("B-TIME.BIN", second, second_body, flags=0x9000,
                                                       extras=b"\x00\xf0"), second_record), {
                                                           FIRST: first, "B-TIME.BIN": second, SECOND: second}
    bad_header = bytes([middle[0] ^ 1]) + middle[1:]
    yield "control-neighbor-header-crc", join(first_record, bad_header, second_record), sources
    yield "control-neighbor-packed-extent", join(first_record,
                                                member(middle_name, TEXT, middle_body, extent_delta=8192), second_record), sources
    yield "control-neighbor-solid-flag", join(first_record,
                                              member("B-SOLID.BIN", second, second_body, flags=0x8010), second_record), {
                                                  FIRST: first, "B-SOLID.BIN": second, SECOND: second}
    yield "control-neighbor-split-flag", join(first_record,
                                              member("B-SPLIT.BIN", second, second_body, flags=0x8002), second_record), {
                                                  FIRST: first, "B-SPLIT.BIN": second, SECOND: second}
    yield "control-main-solid-flag", join(first_record, second_record, flags=0x0008), last_sources
    yield "control-main-volume-flag", join(first_record, second_record, flags=0x0001), last_sources
    yield "control-footer-continued", join(first_record, second_record, end=block(0x7B, 0x4001, b"")), last_sources
    yield "control-footer-missing", join(first_record, second_record, end=b""), last_sources
    yield "control-footer-trailing", join(first_record, second_record, end=END + b"\xe7"), last_sources
    yield "control-first-extra-packed-byte", join(member(FIRST, first, pack(table() + first_body + MAIN[256] + "00") + b"\0"),
                                                  second_record), last_sources
