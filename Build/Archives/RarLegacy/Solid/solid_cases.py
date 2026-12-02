"""Build deterministic solid RAR29 group and member-boundary witnesses."""
import hashlib
import os
from pathlib import Path
import sys
import tempfile


ROOT = Path(__file__).resolve().parent
sys.path[:0] = [str(ROOT), str(ROOT.parent / "MultiNonsolid"), str(ROOT.parent / "GeneralLz")]

from fixtures import join, member, second_payload
from observe import run
from wire_witnesses import (BOOKS, MAIN, NEXT_FORMAT, RECENT, SENTINEL, copy, literals,
                           native_plaintext, normal, pack, pair_walk, short, state, table)


A, B, C, D = ("A-FIRST.BIN", "B-NEXT.BIN", "C-RESET.BIN", "D-NEXT.BIN")
SOLID_ARCHIVE = 0x0008
CONTINUE = 0x8010


def archive(*entries, flags=SOLID_ARCHIVE):
    return join(*entries, flags=flags)


def generate_native(tools, output):
    source = dict(native_plaintext())["native-retained-table-distance-8192"]
    cases = {
        "native-s2-groups": (("-s2", "-ts-"), dict.fromkeys((A, B, C, D), source), 1577836800000000000),
        "native-s-full": (("-s", "-ts-"), dict.fromkeys((A, B, C, D), source), 1577836800000000000),
        "native-s2-file-times": (("-s2", "-tsm+", "-tsc-", "-tsa-"), dict.fromkeys((A, B, C, D), source), 1577836801123456700),
        "native-store-interleaved": (("-s", "-ts-", "-msSTO"), {
            A: source, "B-STORE.STO": hashlib.shake_256(b"solid store source").digest(512), C: source}, 1577836800000000000),
        "native-store-leading": (("-s", "-ts-", "-msSTO"), {
            "A-STORE.STO": hashlib.shake_256(b"solid leading store").digest(512), B: source, C: source}, 1577836800000000000),
    }
    for stem, (switches, entries, timestamp) in cases.items():
        with tempfile.TemporaryDirectory(prefix="officeimo-rar29-solid-", dir=output) as temp:
            work = Path(temp)
            for name, plain in entries.items():
                source_path = work / name
                source_path.write_bytes(plain)
                source_path.chmod(0o644)
                os.utime(source_path, ns=(timestamp, timestamp))
                observed = source_path.stat()
                if observed.st_mode & 0o777 != 0o644 or observed.st_mtime_ns != timestamp:
                    raise ValueError("Producer inputs require a Linux filesystem with POSIX file modes")
            args = ["a", "-cfg-", "-idq", "-ds", "-ma4", "-m3", "-mc-", "-md64k", *switches,
                    "native.rar", *entries]
            result = run(tools["rar624"], args, work)
            if result.returncode:
                raise ValueError(f"{stem}: RAR producer failed with status {result.returncode} {result.stderr!r}")
            yield stem, (work / "native.rar").read_bytes(), entries


def parent_member(terminal, *, name=A, corrupt=False):
    prefix = pair_walk(32)
    history, plain = state(prefix, [(normal(distance, 5), distance, 5) for distance in (51, 70, 91, 9)])
    tape = table() + history + MAIN[256] + terminal
    data = pack(tape)
    return member(name, plain, data, wrong_crc=corrupt), plain


def emit_dependent(group_history, books=BOOKS, *, include_previous=True):
    # The first command deliberately requires bytes from a preceding member.
    main = books[0]
    tape = ""
    output = bytearray(group_history)
    if include_previous:
        tape += main[258]
        copy(output, 9, 5)
        tape += literals(SENTINEL, main)
        output += SENTINEL
    tape += main[262] + RECENT[0]
    copy(output, 51, 2)
    tape += literals(SENTINEL, main)
    output += SENTINEL
    tape += normal(77, 7, main=main) + literals(SENTINEL, main)
    copy(output, 77, 7)
    output += SENTINEL
    return tape, bytes(output[len(group_history):])


def terminal_table_cases():
    formats = {
        "direct": ("", BOOKS),
        "new-base": (table(NEXT_FORMAT), NEXT_FORMAT),
        "new-delta": (table(NEXT_FORMAT, BOOKS), NEXT_FORMAT),
    }
    for terminal in ("00", "01"):
        first_record, first = parent_member(terminal)
        for variant, (prefix, books) in formats.items():
            tape, second = emit_dependent(first, books)
            packed = pack(prefix + tape + books[0][256] + "01")
            continuation = member(B, second, packed, flags=CONTINUE)
            yield f"authored-terminal-{terminal}-{variant}", archive(first_record, continuation), {A: first, B: second}


def low_cases():
    prefix = pair_walk(32)
    left = table() + literals(prefix) + normal(37, 5) + normal(53, 5, "arm")
    group = bytearray(prefix)
    copy(group, 37, 5)
    copy(group, 53, 5)
    first = bytes(group)
    first_record = member(A, first, pack(left + MAIN[256] + "00"))
    for case in ("implicit", "explicit"):
        tape = normal(69, 5, case) + literals(SENTINEL)
        output = group.copy()
        copy(output, 69, 5)
        second = bytes(output[len(first):]) + SENTINEL
        yield f"authored-direct-low-{case}", archive(first_record, member(B, second, pack(tape + MAIN[256] + "01"), flags=CONTINUE)), {
            A: first, B: second}

    first_record = member(A, first, pack(left + MAIN[256] + "01"))
    for wanted in ("resets", "retains"):
        distance = 65 if wanted == "resets" else 69
        output = group.copy()
        copy(output, distance, 5)
        main = NEXT_FORMAT[0]
        tape = table(NEXT_FORMAT, BOOKS) + normal(65, 5, "arm", main) + literals(SENTINEL, main) + main[256] + "01"
        second = bytes(output[len(first):]) + SENTINEL
        yield f"authored-new-table-low-{wanted}", archive(first_record, member(B, second, pack(tape), flags=CONTINUE)), {
            A: first, B: second}


def group_cases():
    for terminal in ("00", "01"):
        first_record, first = parent_member("00")
        tape, second = emit_dependent(first)
        second_record = member(B, second, pack(tape + MAIN[256] + terminal), flags=CONTINUE)
        third_body, third = second_payload()
        yield f"authored-next-group-after-{terminal}", archive(first_record, second_record, member(C, third, third_body)), {
            A: first, B: second, C: third}
        # A previous match, valid under the old history, remains invalid after resetting a group.
        old_history = bytearray(first + second)
        raw = table() + MAIN[258] + literals(SENTINEL) + MAIN[256] + "01"
        copy(old_history, 77, 7)
        bad_third = bytes(old_history[len(first) + len(second):]) + SENTINEL
        yield f"control-next-group-stale-match-after-{terminal}", archive(first_record, second_record, member(C, bad_third, pack(raw))), {
            A: first, B: second, C: bad_third}


def boundary_cases():
    first_record, first = parent_member("00")
    tape, second = emit_dependent(first)
    packed = pack(tape + MAIN[256] + "00")
    second_record = member(B, second, packed, flags=CONTINUE)
    last_body, last = second_payload()
    last_record = member(C, last, last_body)
    sources = {A: first, B: second, C: last}
    bad_first, _ = parent_member("00", corrupt=True)
    yield "control-first-data-crc", archive(bad_first, second_record, last_record), sources
    yield "control-dependent-data-crc", archive(first_record, member(B, second, packed, flags=CONTINUE, wrong_crc=True), last_record), sources
    yield "control-dependent-extra-packed-byte", archive(first_record, member(B, second, packed + b"\0", flags=CONTINUE), last_record), sources
    yield "control-dependent-trimmed-packed-byte", archive(first_record, member(B, second, packed[:-1], flags=CONTINUE), last_record), sources
    yield "control-orphan-solid", archive(second_record, last_record), {B: second, C: last}
    yield "control-orphan-main-clear", archive(first_record, second_record, last_record, flags=0), sources

    expected = b"Final history byte is Q"
    changed = expected[:-1] + b"R"
    honest_first = pack(table() + literals(expected) + MAIN[256] + "00")
    changed_first = pack(table() + literals(changed) + MAIN[256] + "00")
    second = b"QQ" + SENTINEL
    packed = pack(short(1) + literals(SENTINEL) + MAIN[256] + "01")
    second_record = member(B, second, packed, flags=CONTINUE)
    yield "authored-final-byte-copy", archive(member(A, expected, honest_first), second_record), {A: expected, B: second}
    yield "control-first-packed-byte", archive(member(A, expected, changed_first), second_record), {A: expected, B: second}
    yield "control-valid-first-with-altered-history", archive(member(A, changed, changed_first), second_record), {A: changed, B: second}


def wrapped_dictionary():
    first = hashlib.shake_256(b"RAR29 solid dictionary wrap").digest(65557)
    first_body = pack(table() + literals(first) + MAIN[256] + "00")
    output = bytearray(first)
    copy(output, 65536, 6)
    output += SENTINEL
    copy(output, 65536, 6)
    output += SENTINEL
    second = bytes(output[len(first):])
    tape = normal(65536, 5) + literals(SENTINEL) + MAIN[258] + literals(SENTINEL) + MAIN[256] + "01"
    return "authored-window-65536-across-boundary", archive(
        member(A, first, first_body), member(B, second, pack(tape), flags=CONTINUE)), {A: first, B: second}


def store_cases():
    middle_name = "B-STORE.STO"
    store = b"Store is opaque to the compressed window.\x00\xec"
    for terminal in ("00", "01"):
        first_record, first = parent_member(terminal)
        if terminal == "00":
            prefix, books = "", BOOKS
        else:
            prefix, books = table(NEXT_FORMAT, BOOKS), NEXT_FORMAT
        for insert in (False, True):
            output_history = first + store if insert else first
            tape, third = emit_dependent(output_history, books)
            packed = pack(prefix + tape + books[0][256] + "01")
            sources = {A: first, middle_name: store, C: third}
            contents = archive(first_record, member(middle_name, store, flags=CONTINUE),
                               member(C, third, packed, flags=CONTINUE))
            yield f"authored-store-after-{terminal}-window-{'includes' if insert else 'excludes'}", contents, sources
        if terminal == "00":
            tape, third = emit_dependent(first)
            packed = pack(tape + MAIN[256] + "01")
            yield "control-opaque-store-data-crc", archive(first_record, member(middle_name, store, flags=CONTINUE, wrong_crc=True),
                                                           member(C, third, packed, flags=CONTINUE)), {A: first, middle_name: store, C: third}
    first_record, first = parent_member("00")
    tape, third = emit_dependent(first)
    mixed = archive(first_record, member(middle_name, store), member(C, third, pack(tape + MAIN[256] + "01"), flags=CONTINUE))
    yield "control-clear-store-before-dependent", mixed, {A: first, middle_name: store, C: third}

    third_body, third = second_payload()
    yield "authored-clear-store-before-clear-lz", archive(first_record, member(middle_name, store), member(C, third, third_body)), {
        A: first, middle_name: store, C: third}
    yield "control-leading-store-with-dependent-flag", archive(member(middle_name, store),
                                                               member(C, third, third_body, flags=CONTINUE)), {middle_name: store, C: third}
