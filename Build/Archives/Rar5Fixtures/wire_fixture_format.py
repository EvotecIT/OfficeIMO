"""Minimal byte/bit emitters and a producer-prefix probe for the RAR5 evidence fixtures."""

import binascii
import hashlib
import itertools
import struct

SIGNATURE = b"Rar!\x1a\x07\x01\x00"
ALPHABETS = {"main": 306, "distance": 64, "low": 16, "repeat": 44}
PRECODE = [4] * 12 + [5] * 8


def sha(data):
    return hashlib.sha256(data).hexdigest()


def vint(number):
    encoded = bytearray()
    while number > 127:
        encoded.append(0x80 | (number & 127))
        number >>= 7
    encoded.append(number)
    return encoded


def outer_header(fields):
    body = vint(len(fields)) + fields
    return struct.pack("<I", binascii.crc32(body)) + body


def wrap(payload, expected, method=3, dictionary_exponent=0, checksum=True,
         expected_size=None, compression_override=None, crc_override=None):
    name = b"payload.bin"
    compression = method << 7 | dictionary_exponent << 10
    if compression_override is not None:
        compression = compression_override
    checksum_bytes = struct.pack("<I", (binascii.crc32(expected) if crc_override is None else crc_override)) if checksum else b""
    fields = bytes([2, 2]) + vint(len(payload)) + bytes([4 if checksum else 0])
    fields += vint(len(expected) if expected_size is None else expected_size)
    fields += bytes([0x20]) + checksum_bytes + vint(compression)
    fields += bytes([0, len(name)]) + name
    return SIGNATURE + outer_header(b"\x01\x00\x00") + outer_header(fields) + payload + outer_header(b"\x05\x00\x00")


def canonical(lengths):
    codes = {}
    code = 0
    old_width = 0
    for width, symbol in sorted((width, symbol) for symbol, width in enumerate(lengths) if width):
        code <<= width - old_width
        if code >= 1 << width:
            raise ValueError("Oversubscribed control vector")
        codes[symbol] = (code, width)
        old_width = width
        code += 1
    return codes


def tree(size, symbols, minimum=2):
    symbols = list(dict.fromkeys(symbols))
    slots = 1 << (max(len(symbols), minimum) - 1).bit_length()
    missing = (value for value in range(size) if value not in symbols)
    symbols = symbols + list(itertools.islice(missing, slots - len(symbols)))
    result = [0] * size
    for symbol in symbols:
        result[symbol] = (slots - 1).bit_length()
    return result


def tables(main, distance=(), low=(), repeat=(), *, use_uniform_low=False):
    vectors = [tree(ALPHABETS["main"], main)]
    vectors.append(tree(ALPHABETS["distance"], distance) if distance else [0] * ALPHABETS["distance"])
    vectors.append([4] * ALPHABETS["low"] if use_uniform_low else tree(ALPHABETS["low"], low) if low else [0] * ALPHABETS["low"])
    vectors.append(tree(ALPHABETS["repeat"], repeat) if repeat else [0] * ALPHABETS["repeat"])
    return dict(zip(ALPHABETS, vectors))


class Bits:
    def __init__(self, tables_by_role):
        self.codes = {role: canonical(lengths) for role, lengths in tables_by_role.items()}
        self.parts = []
        self.spans = []
        self.count = 0

    def add(self, label, value, width):
        if width == 0:
            if value:
                raise ValueError("Non-zero value in empty field")
            return
        if not 0 <= value < 1 << width:
            raise ValueError((label, value, width))
        self.spans.append([self.count, width, label, value])
        self.parts.append(f"{value:0{width}b}")
        self.count += width

    def symbol(self, role, value):
        code, width = self.codes[role][value]
        self.add(f"{role}[{value}]", code, width)

    def literal(self, data):
        for value in data:
            self.symbol("main", value)

    def encoded(self, pad=0):
        bits = "".join(self.parts)
        pad_length = (-len(bits)) % 8
        bits += ("1" if pad else "0") * pad_length
        return bytes(int(bits[index:index + 8], 2) for index in range(0, len(bits), 8))


def write_lengths(bits, vectors, *, precode=PRECODE, run_controls=True, repeat_after_zero_run=False):
    pre_codes = canonical(precode)
    pos = 0
    while pos < len(precode):
        value = precode[pos]
        run = 1
        if run_controls and value == 0:
            while pos + run < len(precode) and precode[pos + run] == 0 and run < 17:
                run += 1
        if run >= 3:
            bits.add("precode zero marker", 15, 4)
            bits.add("precode zeros minus two", run - 2, 4)
        else:
            for width in precode[pos:pos + run]:
                bits.add("precode width", width, 4)
                if width == 15:
                    bits.add("literal precode length 15", 0, 4)
        pos += run

    def level(symbol):
        code, width = pre_codes[symbol]
        bits.add(f"level[{symbol}]", code, width)

    widths = list(itertools.chain.from_iterable(vectors.values()))
    seen_nonzero = False
    for value, group in itertools.groupby(widths):
        run = len(list(group))
        if repeat_after_zero_run and seen_nonzero and value == 0 and run >= 28:
            for zero_code, repeat_code, width in ((18, 16, 3), (19, 17, 7)):
                level(zero_code)
                bits.add("forced zero run extra", 0, width)
                level(repeat_code)
                bits.add("forced repeat run extra", 0, width)
            run -= 28
            repeat_after_zero_run = False

        if value and run_controls:
            seen_nonzero = True
            level(value)
            run -= 1
        while run >= 3 and run_controls:
            if run >= 11 and (19 if not value else 17) in pre_codes:
                count = min(138, run)
                level(19 if not value else 17)
                bits.add("long run extra", count - 11, 7)
            elif (18 if not value else 16) in pre_codes:
                count = min(10, run)
                level(18 if not value else 16)
                bits.add("short run extra", count - 3, 3)
            else:
                break
            run -= count
        for _ in range(run):
            level(value)


def packet(bits, *, last=True, fresh=True, size_bytes=None, pad=0):
    raw = bits.encoded(pad)
    width = size_bytes if size_bytes is not None else max(1, (len(raw).bit_length() + 7) // 8)
    flags = ((bits.count - 1) & 7) | ((width - 1) << 3) | (0x40 if last else 0) | (0x80 if fresh else 0)
    lengths = len(raw).to_bytes(width, "little")
    check = 0x5a ^ flags
    for value in lengths:
        check ^= value
    return bytes([flags, check]) + lengths + raw


def block(vectors, body, *, last=True, fresh=True, size_bytes=None, pad=0,
          precode=PRECODE, run_controls=True, repeat_after_zero_run=False):
    bits = Bits(vectors)
    if fresh:
        write_lengths(bits, vectors, precode=precode, run_controls=run_controls,
                      repeat_after_zero_run=repeat_after_zero_run)
    body(bits)
    raw = packet(bits, last=last, fresh=fresh, size_bytes=size_bytes, pad=pad)
    return raw, {
        "header_hex": raw[:3 + ((raw[0] >> 3) & 3)].hex(),
        "payload_bits": bits.count,
        "spans": bits.spans,
    }


def read_block_envelopes(payload):
    """Describe only outer compressed-block headers in a producer archive."""
    frames = []
    position = 0
    while position < len(payload):
        offset = position
        flags = payload[position]
        size_bytes = 1 + ((flags >> 3) & 3)
        if size_bytes > 3 or position + 2 + size_bytes > len(payload):
            raise ValueError("Invalid block header width")
        header = payload[position:position + 2 + size_bytes]
        total = 0
        for value in header:
            total ^= value
        if total != 0x5a:
            raise ValueError(f"Invalid block header checksum at {offset}: {header.hex()}, xor {total:02x}")
        size = int.from_bytes(header[2:], "little")
        position += len(header)
        if not size or position + size > len(payload):
            raise ValueError("Invalid or truncated block payload")
        flags_count = 1 + (flags & 7)
        frames.append({
            "header_offset_in_member": offset,
            "header_hex": header.hex(),
            "payload_bits": (size - 1) * 8 + flags_count,
            "fresh_tables": bool(flags & 0x80),
            "last": bool(flags & 0x40),
        })
        position += size
        if flags & 0x40:
            if position != len(payload):
                raise ValueError("Data after last block")
            return frames
    raise ValueError("Missing last block marker")



def first_token(payload, first_frame):
    """Inspect the first token of one producer vector; stop before unpacking."""
    header_bytes = len(bytes.fromhex(first_frame["header_hex"]))
    frame_bits = first_frame["payload_bits"]
    data = payload[header_bytes:header_bytes + (frame_bits + 7) // 8]
    position = 0

    def read(width):
        nonlocal position
        if position + width > frame_bits:
            raise ValueError("The producer prefix crossed its frame boundary")
        value = 0
        for _ in range(width):
            value = (value << 1) | ((data[position // 8] >> (7 - position % 8)) & 1)
            position += 1
        return value

    def next_symbol(by_code):
        value = 0
        for width in range(1, 16):
            value = (value << 1) | read(1)
            if (value, width) in by_code:
                return by_code[(value, width)]
        raise ValueError("No code at producer prefix")

    precode = []
    while len(precode) < 20:
        width = read(4)
        if width == 15:
            extension = read(4)
            if extension:
                precode.extend([0] * (extension + 2))
                continue
        precode.append(width)
    if len(precode) != 20:
        raise ValueError("Producer precode overrun")
    pre_codes = {key: symbol for symbol, key in canonical(precode).items()}

    table = []
    while len(table) < 430:
        value = next_symbol(pre_codes)
        if value < 16:
            table.append(value)
        else:
            count = (3 + read(3)) if value % 2 == 0 else (11 + read(7))
            table.extend([table[-1] if value < 18 else 0] * count)
    if len(table) != 430:
        raise ValueError("Producer table overrun")

    token_begin = position
    main_codes = {key: symbol for symbol, key in canonical(table[:306]).items()}
    token = next_symbol(main_codes)
    token_info = {"token": token, "token_bit_offset": token_begin, "after_token_bit_offset": position}
    if token != 256:
        return token_info

    def compact_field():
        width = read(2) + 1
        return sum(read(8) << (8 * index) for index in range(width))

    start = compact_field()
    extent = compact_field()
    kind = read(3)
    descriptor = {"relative_start": start, "extent": extent, "kind": kind}
    if kind == 0:
        descriptor["channels"] = read(5) + 1
    token_info["filter"] = descriptor
    token_info["after_filter_bit_offset"] = position
    return token_info



def read_vint(raw, position):
    value = 0
    for group in range(10):
        byte = raw[position]
        position += 1
        value |= (byte & 127) << (7 * group)
        if byte < 128:
            return value, position
    raise ValueError("Invalid bounded integer")


def parse_outer(raw):
    """Inspect documented outer headers only, independent of coded-payload experiments."""
    if not raw.startswith(SIGNATURE):
        raise ValueError("RAR5 signature missing")
    position = len(SIGNATURE)
    while position < len(raw):
        header_size, start = read_vint(raw, position + 4)
        header_end = start + header_size
        header_crc = struct.unpack_from("<I", raw, position)[0]
        if header_crc != binascii.crc32(raw[position + 4:header_end]):
            raise ValueError("Header CRC mismatch")
        kind, field = read_vint(raw, start)
        flags, field = read_vint(raw, field)
        extra = 0
        if flags & 1:
            extra, field = read_vint(raw, field)
        packed = 0
        if flags & 2:
            packed, field = read_vint(raw, field)
        if kind == 2:
            extra_types = []
            extra_pos = header_end - extra
            while extra_pos < header_end:
                extra_size, extra_body = read_vint(raw, extra_pos)
                extra_kind, _ = read_vint(raw, extra_body)
                extra_types.append(extra_kind)
                extra_pos = extra_body + extra_size
            specific, field = read_vint(raw, field)
            unpacked, field = read_vint(raw, field)
            _, field = read_vint(raw, field)
            if specific & 2:
                field += 4
            if specific & 4:
                field += 4
            compression, field = read_vint(raw, field)
            return {
                "data_offset": header_end,
                "packed_size": packed,
                "unpacked_size": unpacked,
                "version": compression & 63,
                "solid": bool(compression & 64),
                "split": bool(flags & 0x18),
                "encrypted": 1 in extra_types,
                "known_size": not bool(specific & 8),
                "method": (compression >> 7) & 7,
                "dictionary_bytes": 1 << (17 + ((compression >> 10) & 31)),
                "has_crc32": bool(specific & 4),
                "extra_hex": raw[header_end - extra:header_end].hex(),
            }
        position = header_end + packed
    raise ValueError("No file header")
