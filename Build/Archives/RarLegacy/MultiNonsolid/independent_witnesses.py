"""Independent scoped RAR29 multi-member witnesses, authored from the frozen wire brief."""
import hashlib
import struct
import zlib

from independent_oracles import observe, require_exact


def sha(data):
    return hashlib.sha256(data).hexdigest()


magic = b"Rar!\x1a\x07\0"
names = ["FIRST.BIN", "MIDDLE.BIN", "THIRD.BIN"]

def crc(data):
    return zlib.crc32(data)

def header(kind, flags, fields):
    typed = struct.pack("<BHH", kind, flags, len(fields) + 7) + fields
    return struct.pack("<H", crc(typed) & 0xFFFF) + typed

def member(name, packed, clear, method, version, bad_header=False):
    path = name.encode("ascii")
    fields = struct.pack("<IIBIIBBHI", len(packed), len(clear), 3, crc(clear), 0x50210000,
                         version, method, len(path), 0o100644) + path
    record = header(0x74, 0x8000, fields)
    if bad_header:
        record = bytes([record[0] ^ 1]) + record[1:]
    return record + packed

def wrap(records):
    return magic + header(0x73, 0, bytes(6)) + b"".join(records) + header(0x7B, 0x4000, b"")

def pack(bits):
    bits += "0" * (-len(bits) % 8)
    return int(bits, 2).to_bytes(len(bits) // 8, "big")

def body(tables, tokens, terminal):
    # Four width-two precode symbols 0, 4, 18, 19. Emit the declaration with direct 0 and 4.
    pre = ["0010" if value in (0, 4, 18, 19) else "0000" for value in range(20)]
    lengths = ["01" if value in tables else "00" for value in range(404)]
    if sorted(set(tables)) != sorted(tables) or len(tables) != 16:
        raise ValueError("Main alphabet requires 16 distinct width-four symbols")
    codes = {symbol: f"{index:04b}" for index, symbol in enumerate(sorted(tables))}
    stream = "".join(codes[value] + suffix for value, suffix in [*tokens, (256, terminal)])
    return pack("00" + "".join(pre) + "".join(lengths) + stream)

def extend_match(data, distance, length):
    for _ in range(length):
        data.append(data[-distance])

seed_a = b"ABCDEFGHIJKL"
table_a = [*seed_a, 256, 258, 263, 264]
body_a = [(value, "") for value in seed_a] + [(263, "10"), (258, ""), (ord("K"), "")]
plain_a = bytearray(seed_a)
extend_match(plain_a, 3, 2)
extend_match(plain_a, 3, 2)
plain_a.extend(b"K")

seed_c = b"abcdefghij"
table_c = [*seed_c, ord("!"), ord("?"), 256, 258, 263, 264]
body_c = [(value, "") for value in seed_c] + [(263, "01"), (258, ""), (ord("!"), "")]
plain_c = bytearray(seed_c)
extend_match(plain_c, 2, 2)
extend_match(plain_c, 2, 2)
plain_c.extend(b"!")
packed_c = body(table_c, body_c, "01")

plain_b_stored = b"Known exact Store neighbor, with sentinel Rar!\x1a\x07\0 inside."
plain_b_opaque = b"Unavailable contents"
opaque = b"\x80"  # Native-unreadable short PPMd form, selected as unsupported at the mode bit.

def outer(raw):
    pos = 7
    elements = []
    while pos < len(raw):
        stored, kind, flags, size = struct.unpack_from("<HBHH", raw, pos)
        row = {"type": kind, "flags": flags, "start": pos, "headerSize": size}
        row["headerCrcValid"] = stored == crc(raw[pos+2:pos+size]) & 0xFFFF
        pos += size
        if kind == 0x74:
            count = struct.unpack_from("<I",raw,pos-size+7)[0]
            row["packedStart"] = pos
            row["packedSize"] = count
            row["packedSha256"] = sha(raw[pos:pos+count])
            pos += count
        row["next"] = pos
        elements.append(row)
    if pos != len(raw):
        raise ValueError("Outer record chain was not exact")
    return elements

def exact_case(output_directory, readers, case, records, expected, **kwargs):
    output = output_directory / f"{case}.rar"
    output.write_bytes(wrap(records))
    result = observe(output, expected, readers, **kwargs)
    result["outer"] = outer(output.read_bytes())
    return result

def require_selected(proof):
    for reader in ("rar723", "7-Zip"):
        state = proof["readers"][reader]
        if state["listExit"] != 0 or state["list"] != names or state["testExit"] == 0:
            raise ValueError(f"Expected ordered inventory and unsupported full result from {reader}: {state}")
        for offset in (0, 2):
            row = state["members"][offset]
            if row["name"] != names[offset] or row["exit"] != 0 or not row["exact"]:
                raise ValueError(f"The selected neighbor failed in {reader}: {row}")
        row = state["members"][1]
        if row["exit"] == 0 or row["exact"]:
            raise ValueError(f"Unreadable middle unexpectedly succeeded in {reader}: {row}")
    state = proof["readers"]["libarchiveSelected"]
    if state["terminal"] != 1 or [row["name"] for row in state["members"]] != names:
        raise ValueError(f"Unexpected selected libarchive inventory: {state}")
    for offset in (0, 2):
        row = state["members"][offset]
        if row["readStatus"] != 0 or not row["exact"]:
            raise ValueError(f"Selected libarchive neighbor failed: {row}")
    if state["members"][1]["skipped"] != 0:
        raise ValueError("Bad valid-envelope skip")


def replay(output_directory, tools):
    readers = {"rar723": tools["rar723"], "7-Zip": tools["sevenZip"], "libarchive": tools["libarchive"]}
    output_directory.mkdir()
    cases = {}
    for terminal in ("00", "01"):
        first = member(names[0], body(table_a, body_a, terminal), plain_a, 0x33, 29)
        third = member(names[2], packed_c, plain_c, 0x33, 29)
        middle = member(names[1], plain_b_stored, plain_b_stored, 0x30, 20)
        expected = dict(zip(names, (plain_a, plain_b_stored, plain_c), strict=True))
        key = "stored-neighbor-" + terminal
        cases[key] = exact_case(output_directory, readers, key, (first, middle, third), expected)
        require_exact(cases[key], names)

        middle = member(names[1], opaque, plain_b_opaque, 0x33, 29)
        expected = dict(zip(names, (plain_a, plain_b_opaque, plain_c), strict=True))
        key = "opaque-neighbor-" + terminal
        cases[key] = exact_case(output_directory, readers, key, (first, middle, third), expected, skip_names={names[1]})
        require_selected(cases[key])

    first = member(names[0], body(table_a, body_a, "00"), plain_a, 0x33, 29)
    third = member(names[2], packed_c, plain_c, 0x33, 29)
    middle = member(names[1], opaque, plain_b_opaque, 0x33, 29, bad_header=True)
    key = "bad-middle-header"
    cases[key] = exact_case(output_directory, readers, key, (first, middle, third), dict(zip(names, (plain_a, plain_b_opaque, plain_c), strict=True)),
                            skip_names={names[1]})
    outer_rows = cases[key]["outer"]
    if [row["headerCrcValid"] for row in outer_rows] != [True, True, False, True, True]:
        raise ValueError("The invalid-header control altered the wrong physical record")

    middle = member(names[1], plain_b_stored, plain_b_stored, 0x30, 20)
    for key, op in (("stale-previous", (258, "")), ("stale-history", (263, "10"))):
        hypothetical = bytearray(plain_a)
        extend_match(hypothetical, 3, 2)
        contrary = hypothetical[len(plain_a):] + b"!"
        packed = body(table_c, [op, (ord("!"), "")], "00")
        third = member(names[2], packed, contrary, 0x33, 29)
        cases[key] = exact_case(output_directory, readers, key, (first, middle, third), dict(zip(names, (plain_a, plain_b_stored, contrary), strict=True)))
        for tag in ("rar723", "7-Zip"):
            check = cases[key]["readers"][tag]
            if check["members"][0]["exit"] != 0 or not check["members"][0]["exact"]:
                raise ValueError(f"Earlier member failed during {key}: {tag}")
            if check["members"][2]["exit"] == 0 and check["members"][2]["exact"]:
                raise ValueError(f"Stale state was accepted during {key}: {tag}")
        check = cases[key]["readers"]["libarchive"]
        if check["members"][-1]["readStatus"] == 0 and check["members"][-1]["exact"]:
            raise ValueError(f"Stale state was accepted during {key}: libarchive")
    return cases
