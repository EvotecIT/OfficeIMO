"""Qualify reset, dictionary transitions, and empty/predecessor edge cases."""
from author import (block, copy, file_record, filter_marker, solid_vectors,
                    tables, volume)
from produce import read_records, suite
from wire_vectors import offset_code


def candidates(scratch):
    source = next(solid_vectors())
    _, complete, outputs, traces, _ = source
    data = complete[0]
    records = list(read_records(data))
    slices = {row["name"]: data[row["offset"]:row["header_end"] + row["data_size"]]
              for row, _ in records if row["type"] == 2}
    inert = b"uvwxyz"
    stored = file_record("b.bin", inert, inert, method=0, solid=False)
    yield "stored-with-clear-solid-bit", [volume([slices["a.bin"], stored, slices["z.bin"]], solid=True)], outputs | {"b.bin": inert}, traces, False

    directory = b"\x02\x00\x01\x00\xed\x83\x01\x00\x01\x03dir"
    service = b"\x03\x00\x00\x00\x20\x00\x01\x06X-TEST"
    from author import outer_header
    yield "directory-service-interleave", [
        volume([slices["a.bin"], outer_header(directory), outer_header(service), slices["z.bin"]], solid=True)
    ], outputs, traces, False

    before = b"wxyz"
    raw_after = bytes([255, 254, 253, 252])
    vectors = tables([*before, 256])

    def unfinished(bits):
        filter_marker(bits, 0, len(before), len(raw_after), channels=1)
        bits.literal(before)

    a, ta = block(vectors, unfinished)
    z, tz = block(tables(raw_after), lambda bits: bits.literal(raw_after))
    yield "unfinished-filter-before-member-boundary", [
        volume([file_record("a.bin", a, before), file_record("z.bin", z, raw_after, solid=True)], solid=True)
    ], {"a.bin": before, "z.bin": raw_after}, [ta, tz], False

    # Vary raw history so a preserved byte source cannot accidentally be
    # satisfied by zero-filled old storage or an offset in the wrong ring.
    seed = bytes(range(19))
    runs = 82
    expected_size = len(seed) + runs * 4097
    copies, residue = divmod(expected_size, len(seed))
    history = seed * copies + seed[:residue]
    head = tables([*seed, 257, 305], [8])

    def fill(bits):
        bits.literal(seed)
        bits.symbol("main", 305)
        bits.add("match length suffix", 511, 9)
        offset_code(bits, 8, 2, False)
        for _ in range(runs - 1):
            bits.symbol("main", 257)

    filled, tf = block(head, fill)
    variants = [
        ("window-unchanged-512k", 2, 2, 300001, True),
        ("window-grow-256k-to-512k", 1, 2, 300001, False),
        ("window-shrink-within-new-cap", 2, 1, 260001, False),
        ("window-shrink-above-new-cap", 2, 1, 300001, False),
    ]
    for name, first_exp, next_exp, distance, proven_control in variants:
        zero_based = distance - 1
        width = zero_based.bit_length() - 2
        slot = 2 * width + 2 + ((zero_based >> width) & 1)
        suffix = zero_based - ((2 + (slot & 1)) << width)
        match_length = 2 + sum(distance > boundary for boundary in (256, 8192, 262144))
        target = copy(history, distance, match_length)
        next_table = tables([262], [slot], use_uniform_low=True)

        def match(bits):
            bits.symbol("main", 262)
            offset_code(bits, slot, suffix, True)

        continued, tc = block(next_table, match)
        earlier = file_record("a.bin", filled, history, exponent=first_exp)
        later = file_record("z.bin", continued, target, solid=True, exponent=next_exp)
        yield name, [volume([earlier, later], solid=True)], {"a.bin": history, "z.bin": target}, [tf, tc], proven_control
        if proven_control:
            # The old group 128 KiB member stays in front of a fresh 512 KiB
            # starter, then successor's far match verifies the new history.
            prior = data[records[1][0]["offset"]:records[2][0]["offset"]]
            new_starter = file_record("c.bin", filled, history, exponent=first_exp)
            yield "reset-to-larger-window", [
                volume([prior, new_starter, later], solid=True)
            ], {"a.bin": outputs["a.bin"], "c.bin": history, "z.bin": target}, [traces[0], tf, tc], True

    # Prune unrelated earlier native group and then its actual starter, using
    # the exact producer records and native check values, with no wire rewrite.
    native = scratch / "producer/reset-after-two/reset-after-two.rar"
    raw = native.read_bytes()
    native_rows = [row for row, _ in read_records(raw)]
    native_expected = next(members for name, _, members in suite() if name == "reset-after-two")
    group_two = [row for row in native_rows if row.get("name") in ("c.bin", "d.bin")]
    native_end = next(row for row in native_rows if row["type"] == 5)
    prefix = raw[:next(row for row in native_rows if row["type"] == 2)["offset"]]
    endings = raw[native_end["offset"]:]
    build = lambda first: prefix + raw[group_two[first]["offset"]:native_end["offset"]] + endings
    yield "native-second-group-only", [build(0)], {name: native_expected[name] for name in ("c.bin", "d.bin")}, [], True
    yield "native-second-group-without-starter", [build(1)], {"d.bin": native_expected["d.bin"]}, [], False
