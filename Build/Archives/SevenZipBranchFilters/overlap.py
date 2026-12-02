"""Fit and independently check a forward BCJ wire predictor against black-box output."""
import argparse
import collections
import itertools
import json
import random

import matrix
import probe as p


OPCODES = (0xe8, 0xe9)
CANONICAL = (0, 0xff)


def forward_prediction(source, start, *, recent=3, forbid_many=True, protect_input=True, recode="redo"):
    """Experimental forward predictor for comparison to vendor output."""
    data = bytearray(source)
    rejected = []
    events = []
    i = 0
    while i + 5 <= len(data):
        if data[i] not in OPCODES:
            i += 1
            continue
        nearby = [i - index for index in rejected if i - index <= recent]
        rejected = [i - distance for distance in nearby]
        overlap = nearby[-1] if nearby else 0
        old_high = data[i + 4]
        earlier_high = data[i + 4 - overlap] if overlap else None
        if old_high not in CANONICAL:
            why = "high-byte"
        elif forbid_many and len(nearby) > 1:
            why = "multiple-history"
        elif protect_input and earlier_high in CANONICAL:
            why = "canonical-overlap"
        else:
            why = None
        if why:
            rejected.append(i)
            events.append(dict(at=i, distances=nearby, outcome=why, high=old_high, prior_high=earlier_high))
            i += 1
            continue

        pc = (start + i + 5) & 0xffffffff
        operand = int.from_bytes(data[i + 1:i + 5], "little")
        initial = (operand + pc) & 0xffffffff
        value = initial
        outcome = "add" if not overlap else "add-with-history"
        if overlap and overlap < 4:
            width = (4 - overlap) * 8
            lower = (1 << width) - 1
            if ((initial >> (width - 8)) & 255) in CANONICAL:
                outcome = f"recode-distance-{overlap}"
                if recode == "redo":
                    value = (initial ^ lower) + pc
                elif recode == "complement":
                    value = initial ^ lower
                elif recode == "original-complement":
                    value = (operand ^ lower) + pc
                elif recode != "none":
                    raise ValueError(recode)

        result = value & 0x1ffffff
        if result & 0x1000000:
            result |= 0xfe000000
        data[i + 1:i + 5] = result.to_bytes(4, "little")
        events.append(dict(at=i, distances=nearby, operand=f"{operand:08x}", pc=f"{pc:08x}",
                           initial=f"{initial:08x}", stored=f"{result:08x}", outcome=outcome))
        rejected.clear()
        i += 5
    return bytes(data), events


def guarded(data, size):
    assert len(data) <= size
    return bytes(data).ljust(size, b"\x90")


def fit_cases():
    cases = []
    # Force each subset of three recent failed opcode candidates. A single
    # target's high byte is a control independent of the three predecessors.
    for history, top in itertools.product(range(8), (0, 255, 0x7f, 0x80)):
        lane = [0xe8 + (i & 1) if history & (1 << i) else 0x90 for i in range(3)]
        cases.append((f"state-{history}-{top:02x}", guarded(lane + [0xe8, 0x23, 0x89, 0x25, top], 16)))
    # A previous candidate can have a canonical high byte and still be
    # rejected, when yet earlier candidates blocked it. When only that prior
    # candidate remains inside the window, this distinguishes its high byte.
    for start_target in (5, 6):
        for label, top in (("canonical-00", 0), ("canonical-ff", 255), ("noncanonical", 0x22)):
            data = [0xe8, 0xe9, 0x90, 0xe8, 0x7f, 0x80, 0x90, top, 0x23, 0x44, 0x55]
            data[start_target] = 0xe9
            data[start_target + 4] = 0
            cases.append((f"aged-{start_target}-{label}", guarded(data, 16)))
    # Force the first sum to land on both 00 and FF in the protected overlap
    # byte, while the absolute high byte and preceding high byte are legal.
    for distance, destination_high, high in itertools.product((1, 2, 3), (0, 255), (0, 255)):
        bits = (4 - distance) * 8
        position = distance
        operand = (((destination_high << (bits - 8)) - (position + 5)) & ((1 << bits) - 1)) | (high << 24)
        row = bytearray(b"\x90" * 16)
        row[0] = 0xe8
        row[position] = 0xe9
        row[position + 1:position + 5] = operand.to_bytes(4, "little")
        cases.append((f"carry-{distance}-{destination_high:02x}-{high:02x}", bytes(row)))
    for distance, top in itertools.product((4, 5, 6), (0, 255)):
        data = bytearray(b"\x90" * 16)
        data[0] = 0xe9
        data[distance] = 0xe8
        data[distance + 1:distance + 5] = bytes([1, 2, 3, top])
        cases.append((f"expired-{distance}-{top:02x}", bytes(data)))
    return cases


def xz_oracle(xz, rows, start, size):
    raw = b"".join(row for _, row in rows)
    stream = p.xz_encoded(xz, "x86", raw, start, f"--block-size={size}")
    blocks = p.xz_blocks(stream)
    assert len(blocks) == len(rows) and all(block["unpack"] == size for block in blocks)
    assert p.run([xz, "-dc"], stream).stdout == raw
    return {name: block["intermediate"] for (name, _), block in zip(rows, blocks, strict=True)}


def record(name, row, wire, start):
    prediction, events = forward_prediction(row, start)
    return dict(case=name, start=start, plain=row.hex(), observed=wire.hex(),
                predicted=prediction.hex(), events=events)


def fitting(xz):
    rows = fit_cases()
    baseline = xz_oracle(xz, rows, 0, 16)
    for name, row in rows:
        prediction, _ = forward_prediction(row, 0)
        assert baseline[name] == prediction, record(name, row, baseline[name], 0)
    hypotheses = {
        "state_expires_after_two": {"recent": 2},
        "state_expires_after_four": {"recent": 4},
        "ignore_multiple_rejections": {"forbid_many": False},
        "ignore_canonical_overlap_input": {"protect_input": False},
        "plain_pc_add": {"recode": "none"},
        "complement_sum_only": {"recode": "complement"},
        "complement_original_then_add": {"recode": "original-complement"},
    }
    results = {}
    for name, option in hypotheses.items():
        mismatches = [record(label, row, baseline[label], 0) | {"alternative": predicted.hex()}
                      for label, row in rows if (predicted := forward_prediction(row, 0, **option)[0]) != baseline[label]]
        results[name] = dict(mismatches=len(mismatches), first=mismatches[0] if mismatches else None)
    return rows, baseline, results


def holdout_cases(block_size=32):
    rng = random.Random(3499332)
    favoured = [0x00, 0xff, 0x00, 0xff, 0xe8, 0xe8, 0xe9, 0xe9, 0x01, 0xfe, 0x7f, 0x80, 0x90]
    for i in range(4096):
        if i % 4 == 0:
            data = rng.randbytes(block_size)
        elif i % 4 == 1:
            data = rng.randbytes(block_size // 2) + bytes(rng.choices(favoured, k=block_size // 2))
        else:
            data = bytes(rng.choices(favoured, k=block_size))
        yield f"random-{i}", data
    protected_offsets = [(distance, protected) for distance in (1, 2, 3) for protected in (1, 0xfe, 0xf7, 0xf8)]
    protected_offsets.append((4, None))
    for earlier, opcode, (distance, protected), relative_high, after in itertools.product(
            OPCODES, OPCODES, protected_offsets, (0, 255, 0x01, 0xfe),
            (b"\x00\x00\x00\x00", b"\xff\xff\xff\xff")):
        lead = 7
        row = bytearray(b"\x90" * block_size)
        row[lead] = earlier
        branch = lead + distance
        row[branch] = opcode
        row[branch + 1:branch + 5] = bytes([0xf6, 0xff, 0xff, relative_high])
        if protected is not None:
            row[lead + 4] = protected
        row[branch + 5:branch + 10] = b"\xe9" + after
        protected_label = f"{protected:02x}" if protected is not None else "none"
        key = f"structured-{earlier:02x}-{opcode:02x}-{distance}-{protected_label}-{relative_high:02x}-{after.hex()}"
        yield key, bytes(row)
    for length in range(1, 6):
        data = b"\x90" * (block_size - length) + bytes([0xe9]) + b"\xff" * (length - 1)
        yield f"tail-{length}", data


def digest_row_bytes(rows):
    return p.sha(b"".join(row for _, row in rows))


def validate_holdout(z, xz, rows):
    observations = {}
    retained = {}
    for start in (0, 5, 0xff, 0xfffc, 0x7ffffe, 0x800000, 0xfffffe, 0x1ffffff, 0x7fffffff, 0xffffffe5, 0xffffffff):
        actual = xz_oracle(xz, rows, start, 32)
        reaches = collections.Counter()
        examples = {}
        for name, row in rows:
            value, events = forward_prediction(row, start)
            if value != actual[name]:
                raise AssertionError(record(name, row, actual[name], start))
            for event in events:
                outcome = event["outcome"]
                reaches[outcome] += 1
                if outcome not in examples:
                    examples[outcome] = record(name, row, actual[name], start)
                if start == 0 and outcome not in retained:
                    retained[outcome] = (name, row)
        observations[str(start)] = dict(rows=len(rows), transcript_sha256=p.sha(b"".join(actual.values())),
                                        outcome_counts=reaches, examples=examples)
    # Continuous one-folder reading exercise includes cross-row effects. The
    # model was already frozen before the holdout corpus was observed.
    data = b"".join(row for _, row in rows)
    predicted, events = forward_prediction(data, 0)
    source = p.write("x86-fresh-holdout-temporary.bin", data)
    target = p.add(z, "x86-fresh-holdout-temporary.7z", ["-m0=BCJ", "-m1=Copy"], [source.name])
    p.assert_7z(z, target, {source.name: data})
    actual, = p.inspect(target.read_bytes())["packed"]
    assert actual == predicted, next(i for i, (a, b) in enumerate(zip(actual, predicted)) if a != b)
    xz_stream = p.xz_encoded(xz, "x86", data)
    xz_block, = p.xz_blocks(xz_stream)
    assert xz_block["intermediate"] == actual
    decoded = p.run([xz, "-dc"], xz_stream).stdout
    assert decoded == data
    summary = dict(source_sha256=p.sha(data), intermediate_sha256=p.sha(actual),
                   oracle_7z_sha256=p.sha(target.read_bytes()), bytes=len(data),
                   oracle_xz_decoded_sha256=p.sha(decoded),
                   outcome_counts=collections.Counter(event["outcome"] for event in events))
    target.unlink()
    source.unlink()
    return observations, retained, summary


def retained_cases(z, xz, fit_rows, natural_rows):
    # Keep one representative for each isolated state distinction, plus
    # purposeful carry rows that exercise all three protected-byte positions.
    selected = [(name, row) for name, row in fit_rows if name.startswith(("carry-", "aged-")) or name in ("state-7-00", "state-0-00", "expired-4-00")]
    selected.extend(natural_rows.values())
    source_data = b"".join(row for _, row in selected)
    source = p.write("x86-state-machine.bin", source_data)
    archive = p.add(z, "x86-state-machine-copy.7z", ["-m0=BCJ", "-m1=Copy"], [source.name])
    p.assert_7z(z, archive, {source.name: source_data})
    actual, = p.inspect(archive.read_bytes())["packed"]
    predicted, events = forward_prediction(source_data, 0)
    assert predicted == actual
    encoded = p.xz_encoded(xz, "x86", source_data)
    block, = p.xz_blocks(encoded)
    assert block["intermediate"] == actual
    xz_archive = p.write("x86-state-machine.xz", encoded)
    assert p.run([xz, "-dc", xz_archive.name]).stdout == source_data
    lzma2 = p.add(z, "x86-state-machine-lzma2.7z", ["-m0=BCJ", "-m1=LZMA2:d=4k"], [source.name])
    for size in (1, 2, 3, 4, 7):
        chunks = [actual[i:i + size] for i in range(0, len(actual), size)]
        split = p.mutate_lzma2(lzma2, f"x86-state-machine-chunk-{size}.7z", chunks)
        p.assert_7z(z, split, {source.name: source_data})
    p.assert_7z(z, lzma2, {source.name: source_data})
    return dict(archive=p.add_observation(archive), spans=[(name, len(row)) for name, row in selected], events=events)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seven", default=p.Z_DEFAULT)
    parser.add_argument("--xz", default="xz")
    parser.add_argument("--fitting-only", action="store_true")
    args = parser.parse_args()
    p.FIXTURES.mkdir(exist_ok=True)
    fit_rows, baseline, results = fitting(args.xz)
    for name, result in results.items():
        print(f"{name}: {result['mismatches']} contrary fitting rows", flush=True)
    if args.fitting_only:
        return
    holdout = list(holdout_cases())
    holdout_bytes = {row for _, row in holdout}
    assert len(holdout_bytes) == len(holdout)
    assert {row for _, row in fit_rows}.isdisjoint(holdout_bytes)
    outcomes, natural_rows, continuous = validate_holdout(args.seven, args.xz, holdout)
    report = {
        "fitting": {"rows": [record(name, row, baseline[name], 0) for name, row in fit_rows],
                    "input_sha256": digest_row_bytes(fit_rows), "alternatives": results},
        "holdout": {"input_sha256": digest_row_bytes(holdout), "start_points": outcomes, "continuous": continuous},
        "retained": retained_cases(args.seven, args.xz, fit_rows, natural_rows),
    }
    (p.ROOT / "overlap-observations.json").write_text(json.dumps(report, indent=2) + "\n")
    (p.ROOT / "overlap-commands.txt").write_text("\n".join(p.COMMANDS) + "\n")
    (p.ROOT / "sha256.txt").write_text("".join(f"{p.sha(file.read_bytes())}  fixtures/{file.name}\n" for file in sorted(p.FIXTURES.iterdir()) if file.is_file()))
    print(f"Compared {len(fit_rows)} fitting rows and {len(holdout)} disjoint holdout rows at {len(outcomes)} starts.", flush=True)


if __name__ == "__main__":
    main()
