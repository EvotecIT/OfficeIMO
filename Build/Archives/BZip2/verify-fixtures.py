"""Independent finite bzip2 format experiments. Fixture generator, not a codec API."""
from argparse import ArgumentParser
import bz2
from hashlib import sha256
import os
from pathlib import Path
import struct
import subprocess
import sys
import zipfile
import zlib

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "fixtures"
BLOCK = f"{0x314159265359:048b}"
END = f"{0x177245385090:048b}"
MASK32 = (1 << 32) - 1
rows = []


def bits(number, width):
    assert 0 <= number < 1 << width
    return f"{number:0{width}b}"


def pack(bit_string):
    return int(bit_string, 2).to_bytes((len(bit_string) + 7) // 8) if len(bit_string) % 8 == 0 else pack(bit_string + "0" * (-len(bit_string) % 8))


def bit_image(data):
    return "".join(bits(value, 8) for value in data)


def crc(data):
    # Independent equivalence to the reflected ZIP CRC across reversed inputs and output.
    reversal = bytes(int(bits(value, 8)[::-1], 2) for value in range(256))
    return int(bits(zlib.crc32(data.translate(reversal)), 32)[::-1], 2)


def rotated_crc(value):
    return ((value << 1) & MASK32) | (value >> 31)


def save(name, value):
    (DATA / name).write_bytes(value)
    return value


def reference(command, data=None, check=True):
    return subprocess.run(command, input=data, capture_output=True, check=check, timeout=30, cwd=DATA)


def verify(name, value, expected, cli, description):
    save(name, value)
    verdict = reference([cli, "-dc"], value, check=False)
    if verdict.returncode == 0 and not verdict.stderr:
        bzip_verdict = "ok " + str(len(verdict.stdout))
    elif verdict.returncode == 0:
        bzip_verdict = "ok " + str(len(verdict.stdout)) + " (diagnostic)"
    else:
        bzip_verdict = "error " + str(verdict.returncode)
    if expected is not None:
        assert verdict.returncode == 0 and verdict.stdout == expected, (name, verdict.returncode, verdict.stderr)
    try:
        python_out = bz2.decompress(value)
        python_verdict = "ok " + str(len(python_out))
        if expected is not None:
            assert python_out == expected, name
    except (OSError, EOFError, ValueError):
        python_verdict = "error"
        assert expected is None, name
    rows.append((name, description, bzip_verdict, python_verdict, sha256(expected).hexdigest() if expected is not None else ""))
    return verdict.returncode


def rle1(raw):
    from itertools import groupby

    result = bytearray()
    for symbol, group in groupby(raw):
        count = sum(1 for _ in group)
        while count:
            take = min(count, 255)
            result += bytes([symbol]) * min(take, 4)
            if take >= 4:
                result.append(take - 4)
            count -= take
    return result


def last_column(data):
    # A finite cyclic prefix-doubling experiment. Index is the final tie-breaker.
    order = range(len(data))
    ranks = list(data)
    step = 1
    while step < len(data):
        keys = [(rank, ranks[(index + step) % len(data)]) for index, rank in enumerate(ranks)]
        order = sorted(order, key=lambda index: (keys[index], index))
        new_ranks = [0] * len(data)
        for previous, index in zip(order, order[1:]):
            new_ranks[index] = new_ranks[previous] + (keys[index] != keys[previous])
        ranks = new_ranks
        if ranks[order[-1]] == len(data) - 1:
            break
        step *= 2
    return bytes(data[index - 1] for index in order), list(order).index(0)


def tokens(column, alphabet):
    stack = list(alphabet)
    emitted = []
    zeros = 0

    def emit_run(count):
        while count:
            count, remainder = divmod(count - 1, 2)
            emitted.append(remainder)

    for value in column:
        index = stack.index(value)
        if index == 0:
            zeros += 1
            continue
        emit_run(zeros)
        zeros = 0
        emitted.append(index + 1)
        stack.insert(0, stack.pop(index))
    emit_run(zeros)
    return emitted + [len(alphabet) + 1]


def canonical(lengths):
    assigned = {}
    code = 0
    previous_width = 0
    for width, symbol in sorted((width, symbol) for symbol, width in enumerate(lengths)):
        code <<= width - previous_width
        assigned[symbol] = bits(code, width)
        code += 1
        previous_width = width
    return assigned


def balanced(order):
    order = list(order)
    size = len(order)
    width = size.bit_length() - 1
    short_codes = 2 ** (width + 1) - size
    lengths = [0] * size
    for rank, symbol in enumerate(order):
        lengths[symbol] = width + (rank >= short_codes)
    return lengths


def tree_fields(lengths):
    current = lengths[0]
    output = [bits(current, 5)]
    for width in lengths:
        output.append(("10" if width > current else "11") * abs(width - current) + "0")
        current = width
    return "".join(output)


def fixture_block(column, original, block_crc, *, trees=None, selectors=None, alphabet=None,
                  random=0, encoded_tokens=None, selector_bits=None, encoded_trees=None):
    alphabet = sorted(set(column)) if alphabet is None else alphabet
    symbols = tokens(column, alphabet) if encoded_tokens is None else encoded_tokens
    count = len(alphabet) + 2
    if trees is None:
        frequency = [symbols.count(symbol) for symbol in range(count)]
        trees = [balanced(sorted(range(count), key=lambda symbol: (-frequency[symbol], symbol)))] * 2
    groups = (len(symbols) + 49) // 50
    selectors = [0] * groups if selectors is None else selectors
    stack = list(range(len(trees)))
    fields = []
    for tree in selectors:
        index = stack.index(tree)
        fields.append("1" * index + "0")
        stack.insert(0, stack.pop(index))
    encoded_selectors = "".join(fields) if selector_bits is None else selector_bits
    masks = [sum(1 << (15 - (value % 16)) for value in alphabet if value // 16 == band) for band in range(16)]
    flag_mask = sum(1 << (15 - band) for band, mask in enumerate(masks) if mask)
    encoded_map = bits(flag_mask, 16) + "".join(bits(mask, 16) for mask in masks if mask)
    table_bits = "".join(map(tree_fields, trees)) if encoded_trees is None else encoded_trees
    tables = list(map(canonical, trees))
    payload = "".join(tables[selectors[group // 50] if group // 50 < len(selectors) else 0][symbol]
                      for group, symbol in enumerate(symbols))
    return (BLOCK + bits(block_crc, 32) + str(random) + bits(original, 24) + encoded_map
            + bits(len(trees), 3) + bits(len(selectors), 15) + encoded_selectors + table_bits + payload)


def member(blocks, level=1, *, padding=0, crc_delta=0):
    combined = 0
    for block in blocks:
        combined = rotated_crc(combined) ^ int(block[48:80], 2)
    result = bit_image(f"BZh{level}".encode()) + "".join(blocks) + END + bits(combined ^ crc_delta, 32)
    return pack(result + str(padding) * (-len(result) % 8))


def for_raw(raw, transformed=None, **options):
    column, original = last_column(rle1(raw) if transformed is None else transformed)
    return fixture_block(column, original, crc(raw), **options)


def profile(raw):
    # 80,000 raw bytes imply at most 100,000 RLE1 bytes. Fixed cuts make writes reproducible.
    return member([for_raw(raw[start:start + 80000]) for start in range(0, len(raw), 80000)])


def u64(value):
    for trailing in range(8):
        if value < 1 << (7 + 7 * trailing):
            prefix = 0x100 - (1 << (8 - trailing))
            return bytes([prefix | (value >> (8 * trailing))]) + (value % (1 << (8 * trailing))).to_bytes(trailing, "little")
    return b"\xff" + value.to_bytes(8, "little")


def make_7z(packed, raw, properties=None):
    # One one-input/one-output folder with a single member and an unencoded header.
    coder = b"\x03\x04\x02\x02" if properties is None else b"\x23\x04\x02\x02" + u64(len(properties)) + properties
    pack_info = b"\x06\x00\x01\x09" + u64(len(packed)) + b"\x0a\x01" + struct.pack("<I", zlib.crc32(packed)) + b"\x00"
    unpack_info = (b"\x07\x0b\x01\x00\x01" + coder + b"\x0c" + u64(len(raw))
                   + b"\x0a\x01" + struct.pack("<I", zlib.crc32(raw)) + b"\x00")
    filename = b"\x00" + "payload.bin\0".encode("utf-16le")
    header = b"\x01\x04" + pack_info + unpack_info + b"\x00\x05\x01\x11" + u64(len(filename)) + filename + b"\x00\x00"
    start = struct.pack("<QQI", len(packed), len(header), zlib.crc32(header))
    return b"\x37\x7a\xbc\xaf\x27\x1c\x00\x04" + struct.pack("<I", zlib.crc32(start)) + start + packed + header


def make_zip(packed, raw):
    name = b"payload.bin"
    crc_size = struct.pack("<III", zlib.crc32(raw), len(packed), len(raw))
    attrs = struct.pack("<HHHHH", 46, 0, 12, 0, 33)
    local = b"PK\x03\x04" + attrs + crc_size + struct.pack("<HH", len(name), 0) + name + packed
    central = (b"PK\x01\x02" + struct.pack("<H", 46) + attrs + crc_size
               + struct.pack("<HHHHHII", len(name), 0, 0, 0, 0, 0, 0) + name)
    return local + central + b"PK\x05\x06" + struct.pack("<HHHHIIH", 0, 0, 1, 1, len(central), len(local), 0)


def main():
    parser = ArgumentParser()
    parser.add_argument("--bzip2", required=True)
    parser.add_argument("--gnu-tar", required=True)
    parser.add_argument("--seven-zip", required=True)
    cli = parser.parse_args()
    os.environ["PATH"] = str(Path(cli.bzip2).parent) + os.pathsep + os.environ.get("PATH", "")
    DATA.mkdir(exist_ok=True)
    assert crc(b"123456789") == 0xfc891918
    assert crc(b"") == 0
    raw = save("payload.bin", (b"Orbit alpha: 0123456789\n" * 64) + bytes(range(256)) + b"ABCD" * 307)
    empty = verify_fixture("reference-empty.bz2", b"", cli.bzip2)
    ref = verify_fixture("reference-payload.bz2", raw, cli.bzip2)
    ref_level9 = verify_fixture("reference-level9.bz2", raw, cli.bzip2, "-9")
    verify("mixed-level-concat.bz2", empty + ref + empty + ref_level9, raw + raw, cli.bzip2, "mixed-level members with empty members")
    verify("trailing-junk.bz2", ref + b"JUNK", raw, cli.bzip2, "CLI/Python compatibility behavior, reject in strict envelope")
    verify("trailing-zero-byte.bz2", ref + b"\0", raw, cli.bzip2, "separate byte, distinguish from final member pad bits")
    verify("trailing-partial-header.bz2", ref + b"BZh", None, cli.bzip2, "partial next member header")
    verify("truncated-tail.bz2", ref[:-1], None, cli.bzip2, "truncated footer or CRC")
    assert member([]) == empty == bytes.fromhex("425a683117724538509000000000")

    banana = b"banana"
    assert last_column(banana) == (b"nnbaaa", 3)
    banana_block = for_raw(banana)
    assert (32 + len(banana_block) + 80) % 8
    verify("hand-banana.bz2", member([banana_block]), banana, cli.bzip2, "cyclic BWT L=nnbaaa, origPtr=3")
    verify("nonzero-padding.bz2", member([banana_block], padding=1), banana, cli.bzip2, "nonzero final pad accepted")
    verify("nonzero-padding-concat.bz2", member([banana_block], padding=1) + ref, banana + raw, cli.bzip2, "drop final pad bits before next header")
    verify("bad-block-crc.bz2", member([banana_block[:48] + bits(crc(banana) ^ 1, 32) + banana_block[80:]]), None, cli.bzip2, "block CRC altered, footer updated to match stored block CRC")
    verify("bad-combined-crc.bz2", member([banana_block], crc_delta=1), None, cli.bzip2, "valid block CRC, invalid combined CRC")
    verify("bad-origptr.bz2", member([banana_block[:81] + bits(len(banana), 24) + banana_block[105:]]), None, cli.bzip2, "primary row equals decoded BWT length")
    verify("empty-block.bz2", member([fixture_block(b"", 0, 0, alphabet=[65])]), None, cli.bzip2, "empty Huffman block with EOB and nonempty alphabet")
    verify("hand-multiblock.bz2", member([banana_block, for_raw(b"AB" * 40)]), banana + b"AB" * 40, cli.bzip2, "unaligned next block marker, independent combined CRC")

    for label, count in (("4", 0), ("255", 251), ("256", 252), ("259", 255)):
        expected = b"A" * (4 + count)
        verify("rle1-" + label + ".bz2", member([for_raw(expected, b"AAAA" + bytes([count]))]), expected, cli.bzip2, "explicit RLE1 count " + str(count))
    count_equals_literal = b"A" * 69 + b"AAA"
    verify("rle1-count-equals-literal.bz2", member([for_raw(count_equals_literal, b"A" * 8)]),
           count_equals_literal, cli.bzip2, "count A is a distinct byte, then restart same-byte run")
    verify("rle1-missing-count.bz2", member([for_raw(b"AAAA", b"AAAA")]), None, cli.bzip2, "RLE1 needs count byte after a terminal four-byte run")

    for count in (1, 2, 3, 4, 5, 6, 8, 63, 64):
        expected = b"AB" * count
        verify(f"zle-{count}.bz2", member([for_raw(expected)]), expected, cli.bzip2, f"separate RUNA/RUNB sequences with zero-run count {count}")
    for size in (100000, 100002):
        expected = b"AB" * (size // 2)
        column = b"B" * (size // 2) + b"A" * (size // 2)
        wanted = expected if size == 100000 else None
        verify(f"bwt-cap-{size}.bz2", member([fixture_block(column, 0, crc(expected))]), wanted, cli.bzip2, f"BZh1 decoded BWT length {size}")
    expansion = b"A" * (20000 * 259)
    # The 20,000 equal cyclic rotations of each starting position are adjacent.
    # Start byte 65 and tie-break index 0 give the first row.
    expansion_column = b"\xff" * 20000 + b"A" * 80000
    verify("rle1-max-bzh1.bz2", member([fixture_block(expansion_column, 0, crc(expansion))]), expansion, cli.bzip2, "100000 post-RLE1 bytes expand to 5180000 raw bytes")

    expected = bytes(range(256))
    tables = [balanced(range(258)), balanced(reversed(range(258)))]
    for size in (49, 50, 51, 256):
        group_raw = expected[:size]
        group_count = (size + 50) // 50
        group_tables = [balanced(range(size + 2)), balanced(reversed(range(size + 2)))]
        selectors = [group % 2 for group in range(group_count)]
        verify(f"huff-groups-{size}.bz2", member([for_raw(group_raw, trees=group_tables, selectors=selectors)]),
               group_raw, cli.bzip2, f"{size + 1} Huffman symbols including EOB, use different trees")
    verify("selector-too-few.bz2", member([for_raw(expected, trees=tables, selectors=[0])]), None, cli.bzip2, "selector list exhausted before EOB")
    verify("selector-bad-unary.bz2", member([for_raw(banana, selectors=[0], selector_bits="110")]), None, cli.bzip2, "selector index 2 with only 2 tables")
    for count in (2, 18002, 18003, 32767):
        verify(f"selector-extra-{count}.bz2", member([for_raw(banana, selectors=[0] + [1] * (count - 1))]), banana, cli.bzip2, f"valid unused selectors total {count}")
    verify("selector-invalid-extra.bz2", member([for_raw(banana, selectors=[0] * 18003, selector_bits="0" * 18002 + "110")]), None, cli.bzip2, "invalid unary index above retained selector prefix")

    # A full comb-shaped tree with a code length of 20.
    extended = bytes(range(19))
    deep_tree = [*range(1, 20), 20, 20]
    verify("huff-width20.bz2", member([for_raw(extended, trees=[deep_tree] * 2)]), extended, cli.bzip2, "complete tree with longest code 20")
    verify("huff-width21.bz2", member([for_raw(extended, trees=[[*range(1, 20), 21, 21]] * 2)]), None, cli.bzip2, "invalid running length 21")
    one = b"A"
    verify("huff-incomplete.bz2", member([for_raw(one, trees=[[2, 2, 2]] * 2)]), one, cli.bzip2, "unused prefix 11, accepted by reference")
    verify("huff-invalid-delta-initial.bz2", member([for_raw(one, trees=[[1, 2, 2]] * 2,
           encoded_trees=bits(0, 5) + "10" + tree_fields([1, 2, 2])[5:] + tree_fields([1, 2, 2]))]), None, cli.bzip2, "initial length zero with otherwise valid correction")
    slack = bits(1, 5) + "10110" + "100" + "0"
    verify("huff-redundant-delta.bz2", member([for_raw(one, trees=[[1, 2, 2]] * 2,
           encoded_trees=slack + tree_fields([1, 2, 2]))]), one, cli.bzip2, "redundant increment/decrement preserving running-length range")
    verify("map-unused-symbol.bz2", member([for_raw(b"A", alphabet=[0, 65, 255])]), b"A", cli.bzip2, "unused low and high alphabet entries")

    # Locate one legacy flip by oracle; the block bits are constructed from a 630-byte
    # no-run signal. For each candidate, the CRC binds the one-flip output exactly.
    randomized = bytes(index % 251 for index in range(630))
    legacy_column, legacy_pointer = last_column(randomized)
    legacy_block = fixture_block(legacy_column, legacy_pointer, 0, random=1)
    legacy_matches = []
    for index in range(len(randomized)):
        candidate = bytearray(randomized)
        candidate[index] ^= 1
        candidate_block = legacy_block[:48] + bits(crc(candidate), 32) + legacy_block[80:]
        layout = member([candidate_block])
        try:
            if bz2.decompress(layout) == candidate:
                legacy_matches.append((index, bytes(candidate), layout))
        except OSError:
            pass
    assert len(legacy_matches) == 1
    legacy_position, legacy_plain, legacy_wire = legacy_matches[0]
    verify("legacy-randomized.bz2", legacy_wire, legacy_plain, cli.bzip2, f"valid legacy randomized-flag block, inferred bit flip at post-BWT byte index {legacy_position}")

    profile_raw = (raw * 53) + b"end."
    evidence = profile(profile_raw)
    assert evidence == profile(profile_raw)
    assert len(evidence) < len(profile_raw) // 10
    save("profile-input.bin", profile_raw)
    verify("hand-profile.bz2", evidence, profile_raw, cli.bzip2, "deterministic 80000-byte cuts and two frequency-ranked balanced canonical tables")
    verify_fixture("reference-multiblock.bz2", profile_raw, cli.bzip2)
    for name in ("reference-multiblock.bz2", "hand-profile.bz2"):
        bit_stream = bit_image((DATA / name).read_bytes())
        assert bit_stream.count(BLOCK) >= 2
    randomish = b"".join(sha256(struct.pack("<I", index)).digest() for index in range(3700))
    verify("hand-profile-noisy.bz2", profile(randomish), randomish, cli.bzip2, "deterministic SHA256-counter noise, complete 258-symbol alphabet")

    run_containers(cli, raw, ref, evidence, profile_raw)
    report = ["file\tpurpose\tbzip2 1.0.8\tCPython bz2\texpected decoded sha256"]
    report += ["\t".join((*row[:-1], row[-1] or "-")) for row in rows]
    (ROOT / "bzip2-oracles.tsv").write_text("\n".join(report) + "\n", encoding="utf-8")
    (ROOT / "fixtures.sha256").write_text("".join(
        f"{sha256(path.read_bytes()).hexdigest()}  fixtures/{path.name}\n" for path in sorted(DATA.iterdir()) if path.is_file()), encoding="utf-8")
    print(f"Verified {len(rows)} bzip2 fixture observations and {len(list(DATA.iterdir()))} retained files.")


def verify_fixture(name, expected, cli, choice="-1"):
    encoded = reference([cli, choice, "-c"], expected).stdout
    verify(name, encoded, expected, cli, "reference bzip2 " + choice)
    return encoded


def run_containers(cli, raw, ref, evidence, profile_raw):
    for name in ("tar-reference.tar", "gnu-reference.tar.bz2", "reference-bzip2.7z", "reference-solid-bzip2.7z",
                 "reference-delta-bzip2.7z", "reference-bzip2.zip"):
        (DATA / name).unlink(missing_ok=True)
    tar_args = ["--format=ustar", "--mtime=@0", "--owner=0", "--group=0", "--numeric-owner", "--mode=644"]
    gnu_tar = [cli.gnu_tar, *tar_args]
    reference([*gnu_tar, "-cf", "tar-reference.tar", "payload.bin"])
    tar_payload = (DATA / "tar-reference.tar").read_bytes()
    reference([*gnu_tar, "-jcf", "gnu-reference.tar.bz2", "payload.bin"])
    verify("gnu-reference.tar.bz2", (DATA / "gnu-reference.tar.bz2").read_bytes(), tar_payload, cli.bzip2, "GNU tar ustar compressed by bzip2")
    hand_tar = save("hand-profile.tar.bz2", profile(tar_payload))
    verify("hand-profile.tar.bz2", hand_tar, tar_payload, cli.bzip2, "hand profile containing GNU tar ustar")
    # Validate filter completion when the compressed payload is split inside the tar byte sequence.
    split_tar = profile(tar_payload[:1001]) + profile(tar_payload[1001:])
    verify("concat-inside-tar.tar.bz2", split_tar, tar_payload, cli.bzip2, "two bzip2 streams making one tar stream")
    for name in ("gnu-reference.tar.bz2", "hand-profile.tar.bz2", "concat-inside-tar.tar.bz2"):
        assert reference([cli.gnu_tar, "-xjOf", name, "payload.bin"]).stdout == raw
        assert reference(["C:/Windows/System32/tar.exe", "-xOf", name, "payload.bin"]).stdout == raw

    with zipfile.ZipFile(DATA / "reference-bzip2.zip", "w") as archive:
        archive.writestr(zipfile.ZipInfo("payload.bin"), raw, compress_type=zipfile.ZIP_BZIP2, compresslevel=1)
    reference_zip = (DATA / "reference-bzip2.zip").read_bytes()
    fields = struct.unpack_from("<4s5H3I2H", reference_zip)
    _, version, _, method, _, _, zip_crc, packed_size, size, name_len, extra_len = fields
    offset = 30 + name_len + extra_len
    assert (version, method, zip_crc, size) == (46, 12, zlib.crc32(raw), len(raw))
    assert reference_zip[offset:offset + packed_size] == ref
    save("hand-profile-bzip2.zip", make_zip(evidence, profile_raw))
    for name, expected in (("reference-bzip2.zip", raw), ("hand-profile-bzip2.zip", profile_raw)):
        with zipfile.ZipFile(DATA / name) as archive:
            assert archive.testzip() is None
            assert archive.read("payload.bin") == expected
        assert reference([cli.seven_zip, "x", "-so", name, "payload.bin"]).stdout == expected

    seven_zip = [cli.seven_zip, "a", "-t7z", "-m0=BZip2", "-mx=1", "-mhc=off",
                 "-mtm=off", "-mta=off", "-mtc=off", "-mmt=1", "-bd"]
    reference([*seven_zip, "-ms=off", "reference-bzip2.7z", "payload.bin"])
    seven = (DATA / "reference-bzip2.7z").read_bytes()
    off, size, header_crc = struct.unpack_from("<QQI", seven, 12)
    header = seven[32 + off:32 + off + size]
    assert header[:1] == b"\x01" and zlib.crc32(header) == header_crc
    assert b"\x07\x0b\x01\x00\x01\x03\x04\x02\x02" in header
    assert seven[32:36] == b"BZh1" and bz2.decompress(seven[32:32 + off]) == raw
    save("hand-profile-bzip2.7z", make_7z(evidence, profile_raw))
    save("hand-properties-bzip2.7z", make_7z(evidence, profile_raw, b"\x01"))
    save("second.bin", b"Repeated second entry.\n" * 10)
    reference([*seven_zip, "-ms=on", "reference-solid-bzip2.7z", "payload.bin", "second.bin"])
    delta_args = [cli.seven_zip, "a", "-t7z", "-m0=Delta:1", "-m1=BZip2", "-mhc=off",
                  "-mtm=off", "-mta=off", "-mtc=off", "-mmt=1", "-bd"]
    reference([*delta_args, "-ms=off", "reference-delta-bzip2.7z", "payload.bin"])
    layout_report = []
    examples = {
        "reference-bzip2.7z": raw,
        "reference-solid-bzip2.7z": raw,
        "reference-delta-bzip2.7z": raw,
        "hand-profile-bzip2.7z": profile_raw,
        "hand-properties-bzip2.7z": None,
    }
    for name, expected in examples.items():
        wire = (DATA / name).read_bytes()
        header_offset, header_size, header_crc = struct.unpack_from("<QQI", wire, 12)
        plain_header = wire[32 + header_offset:32 + header_offset + header_size]
        assert zlib.crc32(plain_header) == header_crc
        assert zlib.crc32(wire[12:32]) == struct.unpack_from("<I", wire, 8)[0]
        listing = reference([cli.seven_zip, "l", "-slt", name]).stdout.decode()
        result = reference([cli.seven_zip, "x", "-so", name, "payload.bin"], check=False)
        if expected is not None:
            assert result.returncode == 0 and result.stdout == expected, (name, result.stderr)
        lines = [line for line in listing.splitlines() if line.startswith(("Method = ", "Solid = ", "Blocks = "))]
        decoded = sha256(result.stdout).hexdigest()
        layout_report.append(f"{name}\n  nextHeader ({header_size} bytes): {plain_header.hex()}\n"
                             f"  packed ({header_offset} bytes) prefix: {wire[32:42].hex()}\n"
                             f"  {', '.join(lines)}\n  7-Zip extraction exit {result.returncode}, output sha256 {decoded}")
    assert reference([cli.seven_zip, "x", "-so", "reference-solid-bzip2.7z", "second.bin"]).stdout == (DATA / "second.bin").read_bytes()
    (ROOT / "7z-oracles.txt").write_text("\n\n".join(layout_report) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
