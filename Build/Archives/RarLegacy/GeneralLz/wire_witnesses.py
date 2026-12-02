"""Rebuild selected original RAR29 wire witnesses without decoding an archive."""
import hashlib
import random
import struct
import zlib


MEMBER = "PAYLOAD.BIN"
SENTINEL = b"\xf6\x8c\xe3\xf7\x0f"


def bits(value, width):
    if not 0 <= value < 1 << width:
        raise ValueError(f"{value} does not fit in {width} bits")
    return f"{value:0{width}b}" if width else ""


def canonical(lengths):
    result = {}
    code = 0
    depth = 0
    for width, symbol in sorted((width, symbol) for symbol, width in lengths.items() if width):
        code <<= width - depth
        if code >= 1 << width:
            raise ValueError("Oversubscribed witness alphabet")
        result[symbol] = bits(code, width)
        depth = width
        code += 1
    if not result or code != 1 << depth:
        raise ValueError("Incomplete witness alphabet")
    return result


def dense(lengths):
    return canonical(dict(enumerate(lengths)))


def pack(tape):
    tape += "0" * (-len(tape) % 8)
    return bytes(int(tape[start:start + 8], 2) for start in range(0, len(tape), 8))


def block(kind, flags, fields):
    header = struct.pack("<BHH", kind, flags, len(fields) + 7) + fields
    return struct.pack("<H", zlib.crc32(header) & 0xFFFF) + header


def wrap(tape, plain, *, wrong_crc=False):
    packed = pack(tape)
    name = MEMBER.encode("ascii")
    crc = zlib.crc32(plain) ^ int(wrong_crc)
    fields = struct.pack("<IIBIIBBHI", len(packed), len(plain), 3, crc,
                         0x50210000, 29, 0x33, len(name), 0o100644) + name
    return (b"Rar!\x1a\x07\0" + block(0x73, 0, bytes(6)) + block(0x74, 0x8000, fields)
            + packed + block(0x7B, 0x4000, b""))


def copy(plain, distance, length):
    for _ in range(length):
        plain.append(plain[-distance])


def pair_walk(alphabet_size):
    # Eulerian walk with every ordered two-byte pair occurring once.
    randomizer = random.Random(1)
    edges = [list(range(alphabet_size)) for _ in range(alphabet_size)]
    for neighbors in edges:
        randomizer.shuffle(neighbors)
    stack, ordered = [0], []
    while stack:
        vertex = stack[-1]
        if edges[vertex]:
            stack.append(edges[vertex].pop())
        else:
            ordered.append(stack.pop())
    return bytes(reversed(ordered))


def native_plaintext():
    cases = {
        "native-short-256": (32, 256, 2),
        "native-new-and-recent": (32, 512, 272),
        "native-retained-table-distance-8192": (128, 8192, 26),
    }
    for name, (alphabet, distance, length) in cases.items():
        plain = bytearray(pair_walk(alphabet) + b"\xe7")
        copy(plain, distance, length)
        yield name, bytes(plain)


MAIN = dense([8] * 213 + [9] * 86)
DISTANCE = dense([5] * 4 + [6] * 56)
LOW = dense([4] * 15 + [5] * 2)
RECENT = dense([4] * 4 + [5] * 24)
BOOKS = MAIN, DISTANCE, LOW, RECENT
NEXT_FORMAT = dense([9] * 86 + [8] * 213), DISTANCE, LOW, RECENT


def widths(books):
    return [len(book[index]) for book in books for index in range(len(book))]


def table(books=BOOKS, baseline=None):
    values = widths(books)
    if baseline:
        values = [(new - old) % 16 for new, old in zip(values, widths(baseline), strict=True)]
    unique = sorted(set(values))
    depth = (len(unique) - 1).bit_length()
    shorter = (1 << depth) - len(unique)
    meta = [0] * 20
    for index, value in enumerate(unique):
        meta[value] = depth - (index < shorter)
    codes = dense(meta)
    return preamble(meta, baseline is not None) + "".join(codes[value] for value in values)


def preamble(meta, retained):
    return f"0{int(retained)}" + "".join(bits(value, 4) for value in meta)


def slot(value, base, extra_widths):
    for index, width in enumerate(extra_widths):
        limit = base + (1 << width)
        if base <= value < limit:
            return index, value - base, width
        base = limit
    raise ValueError("Witness value exceeds slot prefix")


def normal(distance, raw_length, low="explicit", main=MAIN):
    length_slot, extra, length_bits = slot(raw_length, 3, [0] * 8 + [n for n in range(1, 6) for _ in range(4)])
    word = main[271 + length_slot] + bits(extra, length_bits)
    index, extra, width = slot(distance, 1, [0] * 4 + [n for n in range(1, 15) for _ in range(2)])
    word += DISTANCE[index]
    if width < 4:
        return word + bits(extra, width)
    word += bits(extra >> 4, width - 4)
    if low == "explicit":
        return word + LOW[extra & 15]
    if low == "arm":
        return word + LOW[16]
    if low == "implicit":
        return word
    raise ValueError(f"Unknown low-nibble witness mode {low}")


def short(distance):
    index, extra, width = slot(distance, 1, (2, 2, 3, 4, 5, 6, 6, 6))
    return MAIN[263 + index] + bits(extra, width)


def literals(plain, main=MAIN):
    return "".join(main[value] for value in plain)


def state(history, events):
    plain = bytearray(history)
    tape = literals(plain)
    for word, distance, length in events:
        tape += word + literals(SENTINEL)
        copy(plain, distance, length)
        plain += SENTINEL
    return tape, bytes(plain)


def terminal(body):
    return table() + body + MAIN[256] + "01"


def low_witnesses():
    history = pair_walk(32)
    events = [(normal(37, 5), 37, 5), (normal(53, 5, "arm"), 53, 5)]
    for index in range(15):
        distance = 69 + index * 16
        events.append((normal(distance, 5, "implicit"), distance, 5))
        if index == 5:
            events.extend([(normal(9, 5), 9, 5), (short(18), 18, 2)])
    events.append((normal(82, 5), 82, 5))
    tape, plain = state(history, events)
    yield "authored-low-repeat", terminal(tape), plain

    initial = history + b"\xf6"
    plain = bytearray(initial)
    copy(plain, 51, 5)
    copy(plain, 67, 5)
    tape = table() + literals(initial) + normal(51, 5) + normal(67, 5, "arm") + MAIN[256] + "1"
    tape += "0" * (-len(tape) % 8)
    new_main = NEXT_FORMAT[0]
    tape += table(NEXT_FORMAT, BOOKS) + normal(81, 5, "arm", new_main)
    tape += literals(SENTINEL, new_main) + new_main[256] + "01"
    copy(plain, 81, 5)
    yield "authored-table-resets-low", tape, bytes(plain) + SENTINEL


def delta_witnesses():
    initial = pair_walk(32) + b"\xf6"
    left = table() + literals(initial) + MAIN[256] + "1"
    left += "0" * (-len(left) % 8)
    meta = [3 if value in (0, 1, 8, 15, 16, 17, 18, 19) else 0 for value in range(20)]
    codes = dense(meta)
    left += preamble(meta, retained=True)
    for operation, count, width, start in ((16, 3, 3, 211), (17, 11, 7, 203)):
        lengths = [8] * 213 + [9] * 86
        lengths[start + 1:start + 1 + count] = [8] * count
        lengths[:2] = [9, 9]
        tree = dense(lengths)
        declaration = codes[1] * 2 + codes[0] * (start - 1) + codes[operation] + bits(0, width)
        declaration += codes[0] * (404 - start - 1 - count)
        suffix = bytes((0, 1, 2, 212, 213, 214, 215, 255)) + SENTINEL
        tape = left + declaration + literals(suffix, tree) + tree[256] + "01"
        yield f"authored-delta-repeat-{operation}", tape, initial + suffix

    for operation, count, width in ((18, 3, 3), (19, 11, 7)):
        lengths = [8] * 213 + [9] * 86
        lengths[225:225 + count] = [0] * count
        lengths[240:240 + count] = [8] * count
        tree = dense(lengths)
        declaration = codes[0] * 225 + codes[operation] + bits(0, width)
        declaration += codes[0] * (15 - count) + codes[15] * count + codes[0] * (164 - count)
        suffix = bytes((1, 2, 241, 242, 255, 0x8c, 0xf7, 0x0f))
        tape = left + declaration + literals(suffix, tree) + tree[256] + "01"
        yield f"authored-delta-zero-{operation}", tape, initial + suffix


def authored():
    for name, tape, plain in (*low_witnesses(), *delta_witnesses()):
        yield name, wrap(tape, plain), plain

    history = hashlib.shake_256(b"v29 history").digest(65537)
    tape, plain = state(history, [(normal(65536, 5), 65536, 6)])
    yield "authored-window-65536", wrap(terminal(tape), plain), plain

    history = pair_walk(32)
    tape, plain = state(history, [(normal(500, 7), 500, 7)])
    body = terminal(tape)
    yield "control-wrong-crc", wrap(body, plain, wrong_crc=True), plain
    yield "control-packed-extra-byte", wrap(body + "0" * 8, plain), plain
    yield "control-packed-trimmed", wrap(body[:-(len(MAIN[256]) + 17)], plain), plain
    tape = table() + MAIN[257] + literals(history)
    yield "control-vm-marker", wrap(tape, history), history
    tape = table() + MAIN[259] + RECENT[0] + literals(history) + MAIN[256] + "01"
    yield "control-missing-recent", wrap(tape, history), history
