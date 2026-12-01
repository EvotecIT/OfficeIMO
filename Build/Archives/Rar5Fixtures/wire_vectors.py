"""Authored synthetic RAR5 packets and byte-exact semantic expectations."""

import struct

from wire_fixture_format import block, tables


def collect_vectors():
    vectors = tables(b"ABCD")
    for method in range(1, 6):
        output = b"DABCBAD"
        yield f"method-{method}", [block(vectors, lambda bits: bits.literal(output))], output, {"method": method}
    output = b"ABCDA"
    yield "padding-ones", [block(vectors, lambda bits: bits.literal(output), pad=1)], output, {}
    output = b"DCABABCAAD"
    yield "reuse-tables", [
        block(vectors, lambda bits: bits.literal(output[:5]), last=False, pad=1),
        block(vectors, lambda bits: bits.literal(output[5:]), fresh=False),
    ], output, {}
    yield "replace-tables", [
        block(vectors, lambda bits: bits.literal(b"DAB"), last=False),
        block(tables(b"WXYZ"), lambda bits: bits.literal(b"XYXWYZ")),
    ], b"DABXYXWYZ", {}
    for width, count in ((2, 1400), (3, 270000)):
        text = bytes(range(4)) * count
        data = block(tables(range(4)), lambda bits: bits.literal(text), size_bytes=width)
        data[1]["spans"] = data[1]["spans"][:25] + data[1]["spans"][-8:]
        data[1]["spans_sampled"] = True
        yield f"frame-size-{width}", [data], text, {}
    # A complete eight-symbol precode with explicit zero groups.
    sparse_precode = [0] * 20
    for level in (0, 1, 2, 3, 4, 16, 18, 19):
        sparse_precode[level] = 3
    output = b"BDAC"
    yield "precode-zero-escape", [block(vectors, lambda bits: bits.literal(output), precode=sparse_precode)], output, {}
    # Length-15 precode leaf is used to carry a nonzero code length.
    deep_precode = [0] * 20
    for index in range(14):
        deep_precode[index] = index + 1
    deep_precode[18] = deep_precode[19] = 15
    yield "precode-literal-fifteen", [
        block(vectors, lambda bits: bits.literal(output), precode=deep_precode)
    ], output, {}
    many_literals = tables(range(64))
    output = bytes([63, 1, 33, 42, 0])
    yield "long-repeat-level", [block(many_literals, lambda bits: bits.literal(output))], output, {}

    # The nonzero A length precedes a long zero gap. Repeating a stale
    # nonzero width instead of the last zero would shift codes for q/r/z.
    raw = b"qzArAzrq"
    vectors = tables(b"Aqrz")
    yield "repeat-length-after-zero-run", [
        block(vectors, lambda bits: bits.literal(raw), repeat_after_zero_run=True),
    ], raw, {}


    # Distance-1 overlap, then last-length repeat. Split the stream so the
    # second block must reuse both Huffman codes and the member history.
    vectors = tables([ord("Z"), 270, 257], [0])
    def overlap(bits):
        bits.literal(b"Z")
        bits.symbol("main", 270)
        bits.add("length extension", 1, 1)
        bits.symbol("distance", 0)
    yield "overlap-cross-block", [
        block(vectors, overlap, last=False),
        block(vectors, lambda bits: bits.symbol("main", 257), fresh=False)
    ], b"Z" * 23, {}
    # Each selected repeat distance leaves a distinct byte suffix.
    literals = b"abcdefghijklmnop"
    vectors = tables([*literals, 257, 258, 259, 260, 261, 262], [0, 1, 2, 3], repeat=[8])
    def rotates(bits):
        bits.literal(literals)
        for distance_slot in range(4):
            bits.symbol("main", 262)
            bits.symbol("distance", distance_slot)
        for repeat_symbol in (261, 260, 259, 258):
            bits.symbol("main", repeat_symbol)
            bits.symbol("repeat", 8)
            bits.add("repeat length extension", 0, 1)
        bits.symbol("main", 257)
    output = bytearray(literals)
    for length, distance in [(2, 1), (2, 2), (2, 3), (2, 4), (10, 1), (10, 3), (10, 1), (10, 1), (10, 1)]:
        for _ in range(length):
            output.append(output[-distance])
    yield "repeat-rotation", [block(vectors, rotates)], bytes(output), {}



def length_bits(bits, width, value):
    bits.add("length suffix", value, width)


def offset_code(bits, slot, suffix, uniform_low):
    bits.symbol("distance", slot)
    width = max(0, (slot - 2) // 2)
    if width < 4:
        bits.add("distance suffix", suffix, width)
    else:
        bits.add("distance upper suffix", suffix >> 4, width - 4)
        if uniform_low:
            bits.add("identity low nibble", suffix & 15, 4)
        else:
            bits.symbol("low", suffix & 15)


def literal_with_history(data, operations):
    """Compute expected bytes from the fixture's semantic edit list."""
    result = bytearray(data)
    for length, distance in operations:
        for _ in range(length):
            result.append(result[-distance])
    return bytes(result)


def collect_match_vectors():
    # Collect the first and last length of every slot with a distance-1 fill.
    vectors = tables([113, 124, 258, *range(262, 306)], [0], repeat=range(44))
    test_slots = [(slot, upper) for slot in range(44) for upper in (False, True)]
    expected_lengths = [2, 3, 4, 5, 6, 7, 8, 9]
    for low, step in [(10, 2), (18, 4), (34, 8), (66, 16), (130, 32),
                      (258, 64), (514, 128), (1026, 256), (2050, 512)]:
        for index in range(4):
            expected_lengths.append(low + index * step)
    expected = bytearray(b"q")
    for slot, upper in test_slots:
        count = expected_lengths[slot]
        if upper and slot >= 8:
            count += (1 << (slot // 4 - 1)) - 1
        expected.extend((b"q" * count + b"|q") * 2)

    def all_lengths(bits):
        bits.literal(b"q")
        for slot, upper in test_slots:
            bits.symbol("main", 262 + slot)
            width = max(0, slot // 4 - 1)
            length_bits(bits, width, (1 << width) - 1 if upper else 0)
            bits.symbol("distance", 0)
            bits.literal(b"|q")
            bits.symbol("main", 258)
            bits.symbol("repeat", slot)
            length_bits(bits, width, (1 << width) - 1 if upper else 0)
            bits.literal(b"|q")

    yield "all-length-slot-edges", [block(vectors, all_lengths)], bytes(expected), {}
    # Build 266,371 bytes of history with an overlapping periodic copy. The
    # prime period makes the two distances around each milestone distinguishable.
    seed = bytes(range(19))
    fill_repetitions = 65
    seed_distance_slot = 8
    distance_cases = [
        # slot, suffix, semantic distance, semantic new-match length
        (0, 0, 1, 2), (1, 0, 2, 2), (2, 0, 3, 2), (3, 0, 4, 2),
        (4, 0, 5, 2), (5, 1, 8, 2), (8, 5, 22, 2), (9, 7, 32, 2),
        (10, 5, 38, 2), (12, 25, 90, 2), (15, 63, 256, 2), (16, 0, 257, 3),
        (25, 2047, 8192, 3), (26, 0, 8193, 4),
        (35, 65535, 262144, 4), (36, 0, 262145, 5),
    ]
    for uniform in (False, True):
        vectors = tables([*seed, 257, 258, 262, 305],
                         [seed_distance_slot, *[item[0] for item in distance_cases]],
                         [0, 5, 9, 15], [1], use_uniform_low=uniform)

        def with_offsets(bits):
            bits.literal(seed)
            bits.symbol("main", 305)
            length_bits(bits, 9, 511)
            offset_code(bits, seed_distance_slot, 2, uniform)
            for _ in range(fill_repetitions - 1):
                bits.symbol("main", 257)
            for slot, suffix, distance, _ in distance_cases:
                bits.symbol("main", 262)
                offset_code(bits, slot, suffix, uniform)
            bits.symbol("main", 257)
            bits.symbol("main", 258)
            bits.symbol("repeat", 1)
            bits.symbol("main", 257)
        hist = [(4097, 19)] * fill_repetitions
        semantic = [(length, dist) for _, _, dist, length in distance_cases] + [(5, 262145), (3, 262145), (3, 262145)]
        text = literal_with_history(seed, hist + semantic)
        label = "offset-uniform-low" if uniform else "offset-huffman-low"
        yield label, [block(vectors, with_offsets)], text, {"dictionary_exponent": 2}

    vectors = tables([*seed, 257, 262, 305], [seed_distance_slot, 33], use_uniform_low=True)

    def ring_wrap(bits):
        bits.literal(seed)
        bits.symbol("main", 305)
        length_bits(bits, 9, 511)
        offset_code(bits, seed_distance_slot, 2, True)
        for _ in range(33):
            bits.symbol("main", 257)
        bits.symbol("main", 262)
        offset_code(bits, 33, 32767, True)

    expected = literal_with_history(seed, [(4097, 19)] * 34 + [(4, 131072)])
    yield "dictionary-window-crossing", [block(vectors, ring_wrap)], expected, {}


def compact(bits, role, value, width):
    bits.add(f"{role} byte count minus one", width - 1, 2)
    for byte in value.to_bytes(width, "little"):
        bits.add(f"{role} byte", byte, 8)


def filter_marker(bits, kind, offset, size, *, offset_bytes=1, size_bytes=1, channels=None):
    bits.symbol("main", 256)
    compact(bits, "filter start", offset, offset_bytes)
    compact(bits, "filter extent", size, size_bytes)
    bits.add("filter type", kind, 3)
    if channels is not None:
        bits.add("channels minus one", channels - 1, 5)


def collect_filter_vectors():
    prefix = b"qRS"
    gap = b"M"
    encoded = bytes([246, 251, 7, 156, 0, 255, 1, 255, 129])
    expected = bytes([10, 100, 255, 15, 100, 0, 8, 101, 127])
    vectors = tables([*prefix, *gap, *encoded, 256, 269], [6])

    def delta(bits):
        bits.literal(prefix)
        filter_marker(bits, 0, len(gap), len(encoded), offset_bytes=2, size_bytes=2, channels=3)
        bits.literal(gap + encoded)
        bits.symbol("main", 269)
        offset_code(bits, 6, 0, False)  # Distance 9, length 9.

    yield "delta-channels-and-raw-history", [block(vectors, delta)], prefix + gap + expected + encoded, {}

    # Nonzero values above byte boundaries distinguish both count fields and
    # the byte order. An early descriptor schedules a region beyond this block.
    prefix = b"x"
    gap = bytes([0x31]) * 258
    encoded = bytes([255]) * 259
    expected = bytes(index % 256 for index in range(1, 260))
    vectors = tables([*prefix, 0x31, 255, 256])

    def later_delta(bits):
        bits.literal(prefix)
        filter_marker(bits, 0, len(gap), len(encoded), offset_bytes=3, size_bytes=4, channels=1)
        bits.literal(gap[:29])

    def final_delta(bits):
        bits.literal(gap[29:] + encoded)

    yield "delta-pending-across-block", [
        block(vectors, later_delta, last=False),
        block(vectors, final_delta, fresh=False),
    ], prefix + gap + expected, {}

    def field(opcode, operand):
        return bytes([opcode]) + struct.pack("<I", operand)

    prefix = b"HEAD-123"
    encoded = (field(0xE8, 0x123) + field(0xE9, 0x234) + field(0xE8, 0xFFFFFFF8)
               + field(0xE8, 0xFFFFFFE8) + field(0xE8, 0xFFFF0000)
               + field(0xE8, 0x01000000) + b"\xE8\x01\x02")
    for kind, operand in ((1, 0x234), (2, 0x226)):
        expected = (field(0xE8, 0x11A) + field(0xE9, operand) + field(0xE8, 0x00FFFFF8)
                    + field(0xE8, 0x00FFFFE8) + field(0xE8, 0xFFFF0000)
                    + field(0xE8, 0x01000000) + b"\xE8\x01\x02")
        vectors = tables([*prefix, *encoded, 256])

        def x86(bits):
            bits.literal(prefix)
            filter_marker(bits, kind, 0, len(encoded))
            bits.literal(encoded)

        yield f"x86-type-{kind}", [block(vectors, x86)], prefix + expected, {}

    prefix = b"off:123"
    encoded = struct.pack("<III", 0xEB000015, 0xEA000020, 0xEB000000) + b"\xEB\x08"
    expected = struct.pack("<III", 0xEB000014, 0xEA000020, 0xEBFFFFFD) + b"\xEB\x08"
    vectors = tables([*prefix, *encoded, 256])

    def arm(bits):
        bits.literal(prefix)
        filter_marker(bits, 3, 0, len(encoded))
        bits.literal(encoded)

    yield "arm-absolute-word-offset", [block(vectors, arm)], prefix + expected, {}



def collect_state_vectors():
    raw = b"AQQAQA"
    vectors = tables(raw)
    vectors["main"] = [0] * 306
    vectors["main"][ord("A")] = vectors["main"][ord("Q")] = 2
    yield "underfull-main-tree-used-prefixes", [block(vectors, lambda bits: bits.literal(raw))], raw, {}

    prefix_code = tables([ord("T"), 262], [0])
    suffix_code = tables([ord("K"), 257])
    def first(bits):
        bits.literal(b"T")
        bits.symbol("main", 262)
        bits.symbol("distance", 0)
    def second(bits):
        bits.symbol("main", 257)
        bits.literal(b"K")
    yield "new-tables-preserve-history", [
        block(prefix_code, first, last=False), block(suffix_code, second)
    ], b"TTTTTK", {}

    vectors = tables([90, 255, 256])
    def adjacent(bits):
        filter_marker(bits, 0, 0, 4, channels=1)
        filter_marker(bits, 0, 4, 4, channels=1)
        filter_marker(bits, 0, 9, 4, channels=1)
        bits.literal(bytes([255]) * 8 + b"Z" + bytes([255]) * 4)
    pattern = bytes([1, 2, 3, 4])
    yield "multiple-pending-delta", [block(vectors, adjacent)], pattern * 2 + b"Z" + pattern, {}

    # Isolate the 24-bit position reduction without retaining a 16 MiB
    # golden several times. The expected operand has offset 1, not 16 MiB + 1.
    encoded = b"\xe8\x18\x00\x00\x00"
    prefix_fill = 1 << 24
    output = bytes(prefix_fill) + b"\xe8\x17\x00\x00\x00"
    vectors = tables([*encoded, 256, 257, 305], [0])
    def wrapped_x86(bits):
        bits.literal(b"\0")
        bits.symbol("main", 305)
        bits.add("length suffix", 511, 9)
        bits.symbol("distance", 0)
        for _ in range((prefix_fill - 1) // 4097 - 1):
            bits.symbol("main", 257)
        filter_marker(bits, 1, 0, len(encoded))
        bits.literal(encoded)
    yield "x86-position-wrap", [block(vectors, wrapped_x86)], output, {}




def duplicate_recent_distance():
    source = b"abcdefghijklmnop"
    vectors = tables([*source, *b"XYZ", 260, 262], [0, 1, 2, 3], repeat=[2])
    def repeats(bits):
        bits.literal(source)
        for slot in (0, 1, 2, 3, 2):
            bits.symbol("main", 262)
            bits.symbol("distance", slot)
        bits.literal(b"XYZ")
        bits.symbol("main", 260)
        bits.symbol("repeat", 2)
    operations = [(2, 1), (2, 2), (2, 3), (2, 4), (2, 3), (4, 3)]
    before_repeat = literal_with_history(source, operations[:-1]) + b"XYZ"
    expected = literal_with_history(before_repeat, operations[-1:])
    assert expected != literal_with_history(before_repeat, [(4, 2)])
    yield "duplicate-new-distance", [block(vectors, repeats)], expected, {}




def far_distance_edges():
    limit = 64 * 1024 * 1024
    seed = bytes(range(19))
    fill_count = (limit - len(seed) + 4096) // 4097
    history_size = len(seed) + fill_count * 4097

    # Endpoints of each contiguous distance band through the 64 MiB ceiling.
    # After the first four single-distance categories, each width has two
    # categories, with the lower half followed by the upper half.
    edge_cases = [(slot, 0, slot + 1) for slot in range(4)]
    first_distance = 5
    for width in range(1, 25):
        band_size = 1 << width
        for slot in (2 * width + 2, 2 * width + 3):
            edge_cases.append((slot, 0, first_distance))
            edge_cases.append((slot, band_size - 1, first_distance + band_size - 1))
            first_distance += band_size
    if edge_cases[-1] != (51, (1 << 24) - 1, limit):
        raise ValueError("Distance endpoints did not reach the profile limit")

    vectors = tables([*seed, 257, 262, 305], range(52), [0, 2, 15])

    def edges(bits):
        bits.literal(seed)
        bits.symbol("main", 305)
        length_bits(bits, 9, 511)
        offset_code(bits, 8, 2, False)
        for _ in range(fill_count - 1):
            bits.symbol("main", 257)
        for slot, suffix, _ in edge_cases:
            bits.symbol("main", 262)
            offset_code(bits, slot, suffix, False)

    tail = bytearray()
    for _, _, distance in edge_cases:
        amount = 2
        for threshold in (256, 8192, 262144):
            if distance > threshold:
                amount += 1
        for _ in range(amount):
            previous = history_size + len(tail) - distance
            next_byte = seed[previous % len(seed)] if previous < history_size else tail[previous - history_size]
            tail.append(next_byte)
    cycles, rest = divmod(history_size, len(seed))
    expected = seed * cycles + seed[:rest] + tail
    sampled = block(vectors, edges)
    spans = sampled[1]["spans"]
    sampled[1]["spans"] = spans[:300] + spans[-380:]
    sampled[1]["spans_sampled"] = True
    sampled[1]["distance_edges"] = edge_cases
    yield "distance-category-edges-64mib", [sampled], expected, {"dictionary_exponent": 9}



def manual_vectors():
    yield from collect_vectors()
    yield from collect_match_vectors()
    yield from collect_filter_vectors()
    yield from collect_extended_vectors()
    yield from collect_state_vectors()
    yield from duplicate_recent_distance()
    yield from far_distance_edges()




def collect_extended_vectors():
    # Distinguish canonical ordering by width then symbol from a uniform tree.
    # The repeated length-15 codes also verify that a deep main code is readable.
    symbols = b"tABdbGEimKlpZQRu"
    output = b"RutAldmKZ"
    vectors = tables(symbols)
    vectors["main"] = [0] * 306
    for width, symbol in enumerate(symbols, 1):
        vectors["main"][symbol] = min(width, 15)
    yield "mixed-main-lengths", [block(vectors, lambda bits: bits.literal(output))], output, {}

    raw = bytes((index * 13 + 5) % 256 for index in range(37))
    tail = bytes(-(raw[index] + raw[index + 1]) % 256 for index in range(0, 10, 2))
    # Five channels have two stored values, so deinterleave to get the expected
    # first 32 output bytes; the second bytes form the five-byte tail.
    expected = bytes([-raw[index] % 256 for index in [0, 2, 4, 6, 8, *range(10, 37)]]) + tail
    vectors = tables([*raw, 256])
    def maximum_channels(bits):
        filter_marker(bits, 0, 0, len(raw), channels=32)
        bits.literal(raw)
    yield "delta-32-channels", [block(vectors, maximum_channels)], expected, {}

    vectors = tables([0, 256, 257, 303, 305], [0])

    def large_delta(bits):
        filter_marker(bits, 0, 0, 1 << 22, size_bytes=3, channels=1)
        bits.literal(b"\0" * 4)
        bits.symbol("main", 305)
        length_bits(bits, 9, 511)
        bits.symbol("distance", 0)
        for _ in range(1022):
            bits.symbol("main", 257)
        remaining = (1 << 22) - 4 - 1023 * 4097
        # Fixture value derives from the semantic remainder, not a codec.
        if remaining != 3069:
            raise ValueError(remaining)
        bits.symbol("main", 303)
        length_bits(bits, 9, remaining - 2562)
        bits.symbol("distance", 0)

    yield "delta-4mib", [block(vectors, large_delta)], bytes(1 << 22), {"dictionary_exponent": 6}


def alter_block_flags(wire, transform):
    change = bytearray(wire)
    previous = change[0]
    change[0] = transform(previous)
    change[1] ^= previous ^ change[0]
    return bytes(change)


def collect_observations():
    """Responses to boundary probes are measurements, never required outcomes."""
    vectors = tables(b"ABCD")
    expected = b"DCABCD"
    raw, trace = block(vectors, lambda bits: bits.literal(expected))
    alternate = [
        ("header-xor", bytes([raw[0], raw[1] ^ 1]) + raw[2:], {}),
        ("reserved-bit-five", alter_block_flags(raw, lambda flags: flags | 0x20), {}),
        ("missing-last-marker", alter_block_flags(raw, lambda flags: flags & 0xbf), {}),
        ("no-first-table", alter_block_flags(raw, lambda flags: flags & 0x7f), {}),
        ("trailing-byte", raw + b"\x00", {}),
        ("crc-mismatch", raw, {"crc_override": 0x12345678}),
        ("unpacked-too-small", raw, {"expected_size": len(expected) - 1, "checksum": False}),
        ("unpacked-too-large", raw, {"expected_size": len(expected) + 1, "checksum": False}),
        ("partially-announced-code", alter_block_flags(raw, lambda flags: (flags & 0xf8) | ((flags - 1) & 7)), {}),
    ]
    if raw[0] & 7 == 0:
        raise ValueError("Final code needs at least two announced bits in its last byte")
    for name, payload, overrides in alternate:
        yield name, payload, expected, overrides, [{"reference_before_mutation": trace}]

    vectors = tables([257, 258], repeat=[0])
    # Uninitialized repeat behavior is recorded for interoperability analysis.
    def uninitialized(bits):
        bits.symbol("main", 257)
        bits.symbol("main", 258)
        bits.symbol("repeat", 0)
    wire, trace = block(vectors, uninitialized)
    yield "uninitialized-repeat", wire, b"\0\0", {}, [trace]

    vectors = tables([97, 262], [1])
    def before_start(bits):
        bits.literal(b"a")
        bits.symbol("main", 262)
        bits.symbol("distance", 1)
    wire, trace = block(vectors, before_start)
    yield "distance-before-available-history", wire, b"a\0\0", {}, [trace]

    vectors = tables([97, 256])
    def filter_outside(bits):
        filter_marker(bits, 0, 1, 2, channels=1)
        bits.literal(b"a")
    wire, trace = block(vectors, filter_outside)
    yield "unfinished-filter", wire, b"a", {}, [trace]

    vectors = tables([255, 256])
    for size in (1, 2, 3):
        def short_delta(bits):
            filter_marker(bits, 0, 0, size, channels=1)
            bits.literal(bytes([255]) * size)
        wire, trace = block(vectors, short_delta)
        yield f"delta-size-{size}", wire, bytes(range(1, size + 1)), {}, [trace]

    vectors = tables(b"ab")
    wire, trace = block(vectors, lambda bits: None)
    yield "empty-compressed-member", wire, b"", {}, [trace]
