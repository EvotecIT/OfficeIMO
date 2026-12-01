"""Isolate optional codec cases and physical cut boundaries."""
from author import (block, copy, file_record, outer_header, solid_vectors,
                    tables, volume)
from produce import read_records


def read_files(path):
    raw = path.read_bytes()
    return {row["name"]: (raw[row["offset"]:row["header_end"] + len(packed)], row, packed)
            for row, packed in read_records(raw) if row["type"] == 2}


def cases(scratch):
    seed_name = "solid-tables-and-state"
    first = read_files(scratch / "authored" / seed_name / (seed_name + ".rar"))
    _, _, plains, traces, _ = next(solid_vectors())
    starter, _, _ = first["a.bin"]
    finish, _, _ = first["z.bin"]
    directory = b"\x02\x00\x01\x00\xed\x83\x01\x00\x01\x03dir"
    service = b"\x03\x00\x00\x00\x20\x00\x01\x06X-TEST"
    for label, item in (("directory-only", directory), ("service-only", service)):
        yield label, [volume([starter, outer_header(item), finish], solid=True)], plains, traces, False

    cached = tables([90, 257])
    middle, tm = block(cached, lambda _: None)
    middle_record = file_record("empty.bin", middle, b"", solid=True)

    def reused(bits):
        bits.symbol("main", 257)
        bits.literal(b"Z")

    packet, tz = block(cached, reused, fresh=False)
    trailing = file_record("z.bin", packet, plains["z.bin"], solid=True)
    yield "empty-installs-tables-and-retains-last", [
        volume([starter, middle_record, trailing], solid=True)
    ], plains | {"empty.bin": b""}, [traces[0], tm, tz], True

    low_name = "window-grow-256k-to-512k"
    low = read_files(scratch / "edges" / low_name / (low_name + ".rar"))
    high_name = "window-shrink-within-new-cap"
    high = read_files(scratch / "edges" / high_name / (high_name + ".rar"))
    repeated = bytes(range(19))
    cycles, tail = divmod(low["a.bin"][1]["unpacked_size"], len(repeated))
    history = repeated * cycles + repeated[:tail]
    inside = copy(history, 260001, 4)
    asks_grow = file_record("z.bin", high["z.bin"][2], inside, solid=True, exponent=2)
    yield "window-grow-match-fits-original-cap", [
        volume([low["a.bin"][0], asks_grow], solid=True)
    ], {"a.bin": history, "z.bin": inside}, [], False

    payload = bytes(range(20, 44)) * 8 + b"\n"
    raw, trace = block(tables(payload), lambda bits: bits.literal(payload))
    expected = {"payload.bin": payload}
    header = len(bytes.fromhex(trace["header_hex"]))
    # Choose the first token with a byte boundary strictly inside its code.
    for bit, count, label, _ in trace["spans"]:
        boundary = (bit // 8 + 1) * 8
        if label.startswith("main[") and bit < boundary < bit + count:
            break
    else:
        raise ValueError("No crossing token")
    offsets = (("header", 1, None), ("table", header + 2, None),
               ("literal-code", header + boundary // 8, {"begin": bit, "end": bit + count,
                                                        "physical_boundary_bit": boundary, "role": label}))
    for region, cut, crossing in offsets:
        name = "split-only-" + region
        plain = expected["payload.bin"]
        record1 = file_record("payload.bin", raw[:cut], plain, split=16)
        record2 = file_record("payload.bin", raw[cut:], plain, split=8)
        impact = trace | {"physical_cuts": [cut], "crossing": crossing}
        yield name, [volume([record1], count=2), volume([record2], count=2, number=1)], expected, [impact], True
