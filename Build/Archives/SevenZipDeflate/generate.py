"""Generate synthetic raw Deflate and 7z fixtures using RFC 1951 and the 7z format document."""
from __future__ import annotations

import hashlib
from pathlib import Path
import struct
import subprocess
import sys
import zlib

ROOT = Path(__file__).resolve().parent
if not __debug__:
    raise SystemExit("The fixture replay requires validation assertions to be enabled.")
if len(sys.argv) != 2:
    raise SystemExit("Usage: python3 generate.py /absolute/path/to/7zz")
SEVEN = Path(sys.argv[1]).resolve()
FIXTURES = ROOT / "fixtures"
NATIVE = ROOT / "native"
DEFLATE = bytes.fromhex("040108")
DEFLATE64 = bytes.fromhex("040109")
CL_ORDER = (16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)


def number(n: int) -> bytes:
    for count in range(8):
        if n < 1 << (7 * (count + 1)):
            prefix = 0xff ^ ((1 << (8 - count)) - 1)
            low = n & ((1 << (8 * count)) - 1)
            return bytes((prefix | (n >> (8 * count)),)) + low.to_bytes(count, "little")
    return b"\xff" + n.to_bytes(8, "little")


def crc(data: bytes) -> int:
    return zlib.crc32(data)


def digest(data: bytes, bad: bool = False) -> bytes:
    return b"\x01" + struct.pack("<I", crc(data) ^ int(bad))


def archive(packed: bytes, entries: list[tuple[str, bytes]], *, method: bytes = DEFLATE,
            props: bytes | None = None, pack_crc: bool | None = False,
            folder_crc: bool | None = False, bad_sub: int = -1,
            declared_size: int | None = None, explicit_in_out: bool = False) -> bytes:
    decoded = b"".join(data for _, data in entries)
    flags = len(method) | (0x20 if props is not None else 0) | (0x10 if explicit_in_out else 0)
    coder = bytes((flags,)) + method
    if explicit_in_out:
        coder += b"\x01\x01"
    if props is not None:
        coder += number(len(props)) + props
    head = bytearray(b"\x01\x04\x06\x00\x01\x09" + number(len(packed)))
    if pack_crc is not None:
        head += b"\x0a" + digest(packed, pack_crc)
    head += b"\x00\x07\x0b\x01\x00\x01" + coder
    head += b"\x0c" + number(len(decoded) if declared_size is None else declared_size)
    if folder_crc is not None:
        head += b"\x0a" + digest(decoded, folder_crc)
    head += b"\x00"
    if len(entries) > 1:
        head += b"\x08\x0d" + number(len(entries)) + b"\x09"
        head += b"".join(number(len(data)) for _, data in entries[:-1])
        head += b"\x0a\x01" + b"".join(
            struct.pack("<I", crc(data) ^ (index == bad_sub))
            for index, (_, data) in enumerate(entries))
        head += b"\x00"
    else:
        head += b"\x08\x00"
    names = b"\x00" + "".join(name + "\0" for name, _ in entries).encode("utf-16le")
    head += b"\x00\x05" + number(len(entries)) + b"\x11" + number(len(names)) + names + b"\x00\x00"
    start = struct.pack("<QQI", len(packed), len(head), crc(head))
    return bytes.fromhex("377abcaf271c0004") + struct.pack("<I", crc(start)) + start + packed + head


class Bits:
    def __init__(self) -> None:
        self.bits: list[int] = []

    def field(self, value: int, width: int) -> None:
        self.bits.extend((value >> bit) & 1 for bit in range(width))

    def code(self, value: int, width: int) -> None:
        self.bits.extend((value >> bit) & 1 for bit in range(width - 1, -1, -1))

    def block(self, final: bool, kind: int) -> None:
        self.field(int(final), 1)
        self.field(kind, 2)

    def fixed(self, symbol: int) -> None:
        if symbol <= 143:
            self.code(symbol + 0x30, 8)
        elif symbol <= 255:
            self.code(symbol - 144 + 0x190, 9)
        elif symbol <= 279:
            self.code(symbol - 256, 7)
        else:
            assert symbol <= 287
            self.code(symbol - 280 + 0xc0, 8)

    def stored(self, data: bytes, final: bool, *, pad: int = 0, bad_nlen: bool = False) -> None:
        self.block(final, 0)
        self.field(pad, (-len(self.bits)) % 8)
        self.field(len(data), 16)
        self.field((len(data) ^ 0xffff) ^ bad_nlen, 16)
        for value in data:
            self.field(value, 8)

    def finish(self, pad: int = 0) -> bytes:
        output = bytearray((len(self.bits) + 7) // 8)
        for index, bit in enumerate(self.bits):
            output[index // 8] |= bit << (index % 8)
        if len(self.bits) % 8:
            output[-1] |= (pad << (len(self.bits) % 8)) & 0xff
        return bytes(output)


def dynamic(*, distance_count: int = 1, distance_width: int = 0, eob: bool = True,
            overrun: bool = False, bad_repeat: bool = False, oversubscribed: bool = False) -> Bits:
    bits = Bits()
    bits.block(True, 2)
    bits.field(0, 5)  # 257 literal/length symbols through EOB
    bits.field(distance_count - 1, 5)
    bits.field(14, 4)  # include the code length for symbol 1, which is 18th in CL_ORDER
    if bad_repeat:
        code_lengths = {16: 1, 18: 1}
    elif oversubscribed:
        code_lengths = {0: 1, 1: 1, 18: 1}
    else:
        code_lengths = {0: 2, 1: 2, 18: 1}
    for symbol in CL_ORDER[:18]:
        bits.field(code_lengths.get(symbol, 0), 3)
    if bad_repeat:
        bits.code(0, 1)  # symbol 16 without a previous value
        bits.field(0, 2)
        return bits
    if oversubscribed:
        return bits
    # Canonical CL alphabet: symbol 18 -> 0, symbol 0 -> 10, symbol 1 -> 11.
    for count in (138 if overrun else 65,):
        bits.code(0, 1)
        bits.field(count - 11, 7)
    if overrun:
        bits.code(0, 1)
        bits.field(127, 7)  # 138 + 138 exceeds the declared 258+ codes for distance_count=1
        return bits
    bits.code(3, 2)  # A at literal position 65
    for count in (138, 52):
        bits.code(0, 1)
        bits.field(count - 11, 7)
    bits.code(3 if eob else 2, 2)
    bits.code(3 if distance_width else 2, 2)
    for _ in range(distance_count - 1):
        bits.code(2, 2)
    bits.code(0, 1)  # A
    if eob:
        bits.code(1, 1)
    return bits


def fixed_a() -> Bits:
    bits = Bits()
    bits.block(True, 1)
    bits.fixed(65)
    bits.fixed(256)
    return bits


def exact_zlib(data: bytes) -> tuple[str, bytes]:
    decoder = zlib.decompressobj(-15)
    try:
        decoded = decoder.decompress(data) + decoder.flush()
    except zlib.error as error:
        return str(error), b""
    if not decoder.eof:
        return "truncated", decoded
    if decoder.unused_data:
        return f"trailing {len(decoder.unused_data)}", decoded
    return "exact", decoded


def zip_method9(packed: bytes, raw: bytes) -> bytes:
    """One ZIP method-9 entry, using ZIP32 lengths, for the independent Info-ZIP oracle."""
    name = b"payload.bin"
    attributes = (21, 0, 9, 0, 0x21, crc(raw), len(packed), len(raw), len(name), 0)
    local = struct.pack("<I5H3I2H", 0x04034b50, *attributes) + name + packed
    central = struct.pack("<I6H3I5H2I", 0x02014b50, 21, *attributes, 0, 0, 0, 0, 0) + name
    end = struct.pack("<I4H2IH", 0x06054b50, 0, 0, 1, 1, len(central), len(local), 0)
    return local + central + end


def run_seven(*args: str, cwd: Path = FIXTURES) -> subprocess.CompletedProcess[bytes]:
    return subprocess.run((str(SEVEN), *args), cwd=cwd, capture_output=True, check=False)


def test_seven(name: str) -> str:
    result = run_seven("t", "-bsp0", name)
    text = (result.stdout + result.stderr).decode(errors="replace").splitlines()
    diagnostics = "; ".join(line.strip() for line in text
                            if any(word in line for word in ("ERROR", "WARN", "Everything is Ok", "Sub items")))
    return f"{result.returncode} {diagnostics}".strip()


def require_seven_data(name: str, entries: list[tuple[str, bytes]]) -> None:
    for entry, expected in entries:
        result = run_seven("x", "-so", "-bsp0", name, entry)
        assert not result.returncode and result.stdout == expected, (name, entry, result.stderr)


class Cursor:
    def __init__(self, data: bytes) -> None:
        self.data = data
        self.i = 0

    def take(self, n: int = 1) -> bytes:
        prior = self.i
        self.i += n
        assert self.i <= len(self.data)
        return self.data[prior:self.i]

    def byte(self) -> int:
        return self.take()[0]

    def expect(self, hex_bytes: str) -> None:
        expected = bytes.fromhex(hex_bytes)
        assert self.take(len(expected)) == expected, (hex_bytes, self.i, self.data.hex())

    def number(self) -> int:
        first = self.byte()
        mask = 0x80
        for n in range(8):
            if not first & mask:
                return ((first & (mask - 1)) << (8 * n)) | int.from_bytes(self.take(n), "little")
            mask >>= 1
        return int.from_bytes(self.take(8), "little")


def inspect_native(name: str, method: str, entries: list[tuple[str, bytes]]) -> str:
    for entry, data in entries:
        source = NATIVE / entry
        source.write_bytes(data)
        # The recorded archives include regular-file mode 0777 in their Unix attributes.
        source.chmod(0o777)
    target = FIXTURES / name
    target.unlink(missing_ok=True)
    made = run_seven("a", "-t7z", f"-m0={method}", "-mhc=off", "-ms=on", "-mtm=off", "-mtc=off", "-mta=off",
                     "-mmt=1", "-bsp0", str(target), *(entry for entry, _ in entries), cwd=NATIVE)
    assert made.returncode == 0, made.stdout + made.stderr
    blob = target.read_bytes()
    assert blob[:6] == bytes.fromhex("377abcaf271c")
    assert struct.unpack_from("<I", blob, 8)[0] == crc(blob[12:32])
    header_offset, header_size, header_crc = struct.unpack_from("<QQI", blob, 12)
    header = blob[32 + header_offset:32 + header_offset + header_size]
    assert crc(header) == header_crc
    reader = Cursor(header)
    reader.expect("010406")
    pack_pos = reader.number()
    assert pack_pos == 0 and reader.number() == 1
    reader.expect("09")
    pack_size = reader.number()
    assert pack_size == header_offset
    reader.expect("00070b010001")
    descriptor = reader.take(4)
    assert descriptor == b"\x03" + (DEFLATE if method == "Deflate" else DEFLATE64)
    reader.expect("0c")
    decoded = b"".join(data for _, data in entries)
    assert reader.number() == len(decoded)
    reader.expect("00080d")
    assert reader.number() == len(entries)
    reader.expect("09")
    assert [reader.number() for _ in entries[:-1]] == [len(data) for _, data in entries[:-1]]
    reader.expect("0a01")
    assert [struct.unpack("<I", reader.take(4))[0] for _, data in entries] == [crc(data) for _, data in entries]
    payload = blob[32:32 + pack_size]
    raw_name = target.with_suffix(".raw")
    raw_name.write_bytes(payload)
    zstate, zbytes = exact_zlib(payload)
    other_fact = ""
    if method == "Deflate":
        assert (zstate, zbytes) == ("exact", decoded)
    else:
        zip_name = target.with_suffix(".zip")
        zip_name.write_bytes(zip_method9(payload, decoded))
        other = subprocess.run(("unzip", "-p", zip_name.name, "payload.bin"), cwd=FIXTURES,
                               capture_output=True, check=False)
        assert other.returncode == 0 and other.stdout == decoded, (zip_name, other.stderr)
        other_fact = "; Info-ZIP exact bytes"
    require_seven_data(name, entries)
    return (f"{name}: descriptor {descriptor.hex(' ')}, PackPos {pack_pos}, packed {pack_size}, "
            f"folder output {len(decoded)}, substreams {[len(data) for _, data in entries]}, "
            f"substream CRCs {[f'{crc(data):08x}' for _, data in entries]}, "
            f"raw first BTYPE {(payload[0] >> 1) & 3}, NextHeaderSize {header_size}, "
            f"zlib {zstate}, 7zz {test_seven(name)}{other_fact}")


def main() -> None:
    FIXTURES.mkdir(exist_ok=True)
    NATIVE.mkdir(mode=0o700, exist_ok=True)
    NATIVE.chmod(0o700)
    (ROOT / "native-evidence.txt").write_text("", encoding="utf-8")
    oracle_rows = ["fixture\tzlib-raw\t7zz-test\tdeclared-folder\tzlib-decoded\tpacked-bytes\tpacked-hex-prefix\tinfozip-method9"]

    def case(name: str, packed: bytes, expected: bytes, *, zresult: str = "exact",
             seven_pass: bool | None = True, entries: list[tuple[str, bytes]] | None = None, **kwargs) -> None:
        archive_name = name + ".7z"
        (FIXTURES / (name + ".raw")).write_bytes(packed)
        entries = entries or [("payload.bin", expected)]
        (FIXTURES / archive_name).write_bytes(archive(packed, entries, **kwargs))
        state, decoded = exact_zlib(packed)
        if zresult == "exact":
            assert (state, decoded) == ("exact", expected), (name, state, decoded[:32])
        elif zresult == "reject":
            assert state != "exact" or decoded != expected, name
        else:
            assert state == zresult and decoded == expected, (name, state, decoded[:32])
        seven = test_seven(archive_name)
        unzip = "n/a"
        if kwargs.get("method") == DEFLATE64:
            zip_name = name + ".zip"
            (FIXTURES / zip_name).write_bytes(zip_method9(packed, expected))
            other = subprocess.run(("unzip", "-p", zip_name, "payload.bin"), cwd=FIXTURES,
                                   capture_output=True, check=False)
            same = other.returncode == 0 and other.stdout == expected
            if seven_pass is not None:
                assert same == seven_pass, (name, other.stderr, len(other.stdout))
            unzip = f"exit {other.returncode}; {'exact bytes' if same else 'mismatch or error'}"
        declared = kwargs.get("declared_size", len(expected))
        oracle_rows.append(f"{name}\t{state}\t{seven}\t{declared}\t{len(decoded)}\t{len(packed)}\t{packed[:24].hex()}\t{unzip}")
        (ROOT / "oracles.tsv").write_text("\n".join(oracle_rows) + "\n", encoding="utf-8")
        if seven_pass is not None:
            assert seven.startswith("0 ") == seven_pass, (name, seven)
        if seven_pass:
            require_seven_data(archive_name, entries)

    a = fixed_a()
    assert len(a.bits) == 18 and a.finish() == bytes.fromhex("730400")
    case("fixed-a", a.finish(), b"A")
    case("fixed-nonzero-final-pad", a.finish(0xff), b"A")
    case("fixed-trailing-zero", a.finish() + b"\x00", b"A", zresult="trailing 1", seven_pass=False)
    case("fixed-trailing-junk", a.finish() + b"\xde\xad", b"A", zresult="trailing 2", seven_pass=False)
    case("fixed-concatenated", a.finish() + a.finish(), b"A", zresult="trailing 3", seven_pass=False)
    case("fixed-truncated-final", a.finish()[:-1], b"A", zresult="truncated", seven_pass=False)
    empty = Bits()
    empty.block(True, 1)
    empty.fixed(256)
    case("fixed-empty", empty.finish(0xff), b"", pack_crc=None, folder_crc=None)
    case("fixed-empty-with-trailing-zero", empty.finish() + b"\x00", b"", zresult="trailing 1", seven_pass=None,
         pack_crc=None, folder_crc=None)
    case("fixed-empty-declaration-nonempty-payload", a.finish(), b"", zresult="reject", seven_pass=None,
         pack_crc=None, folder_crc=None)
    case("fixed-declared-zero-with-output", a.finish(), b"A", declared_size=0, seven_pass=None)
    two = Bits()
    two.block(True, 1)
    two.fixed(65)
    two.fixed(66)
    two.fixed(256)
    case("fixed-size-small", two.finish(), b"AB", declared_size=1, seven_pass=False)
    case("fixed-size-small-matching-prefix-crc", two.finish(), b"A", zresult="reject", seven_pass=False)
    case("fixed-size-large", a.finish(), b"A", declared_size=2, seven_pass=False)
    case("fixed-no-digests", a.finish(), b"A", pack_crc=None, folder_crc=None)
    case("fixed-bad-pack-crc", a.finish(), b"A", pack_crc=True)
    case("fixed-bad-folder-crc", a.finish(), b"A", folder_crc=True, seven_pass=False)
    case("fixed-explicit-empty-properties", a.finish(), b"A", props=b"")
    case("fixed-nonempty-properties", a.finish(), b"A", props=b"\x01", seven_pass=False)
    case("fixed-explicit-one-to-one", a.finish(), b"A", explicit_in_out=True)
    case("deflate64-common-fixed-a", a.finish(), b"A", method=DEFLATE64)
    case("fixed-zlib-wrapper", zlib.compress(b"A"), b"A", zresult="reject", seven_pass=False)
    case("reserved-block-type", b"\x07", b"A", zresult="reject", seven_pass=False)

    stored = Bits()
    stored.stored(b"AB", True, pad=31)
    case("stored-nonzero-alignment", stored.finish(), b"AB")
    wrong = Bits()
    wrong.stored(b"AB", True, bad_nlen=True)
    case("stored-bad-nlen", wrong.finish(), b"AB", zresult="reject", seven_pass=False)
    case("stored-truncated", stored.finish()[:-1], b"AB", zresult="reject", seven_pass=False)
    no_final = Bits()
    no_final.stored(b"AB", False)
    case("stored-missing-final-block", no_final.finish(), b"AB", zresult="truncated", seven_pass=False)

    mixed = Bits()
    mixed.block(False, 1)
    mixed.fixed(65)
    mixed.fixed(256)
    mixed.block(True, 1)
    mixed.fixed(263)  # length nine
    mixed.code(0, 5)  # distance one, referencing the prior block and overlapping output
    mixed.fixed(256)
    case("fixed-cross-block-solid", mixed.finish(0xff), b"A" * 10, entries=[("a.bin", b"A" * 4), ("b.bin", b"A" * 6)])
    case("fixed-cross-block-bad-substream", mixed.finish(), b"A" * 10,
         entries=[("a.bin", b"A" * 4), ("b.bin", b"A" * 6)], bad_sub=1, seven_pass=False)
    incomplete = Bits()
    incomplete.block(True, 1)
    incomplete.fixed(257)
    incomplete.code(0, 5)
    incomplete.fixed(256)
    case("fixed-distance-before-history", incomplete.finish(), b"A", zresult="reject", seven_pass=False)
    reserved = Bits()
    reserved.block(True, 1)
    reserved.fixed(286)
    reserved.fixed(256)
    case("fixed-reserved-length-286", reserved.finish(), b"A", zresult="reject", seven_pass=False)

    case("dynamic-one-literal-no-distances", dynamic().finish(0xff), b"A")
    case("dynamic-single-distance-code", dynamic(distance_width=1).finish(), b"A")
    case("dynamic-hdist-32-unused", dynamic(distance_count=32).finish(), b"A", zresult="reject", seven_pass=False)
    case("dynamic-missing-eob", dynamic(eob=False).finish(), b"A", zresult="reject", seven_pass=False)
    case("dynamic-oversubscribed-code-lengths", dynamic(oversubscribed=True).finish(), b"A",
         zresult="reject", seven_pass=False)
    case("dynamic-repeat-before-first", dynamic(bad_repeat=True).finish(), b"A", zresult="reject", seven_pass=False)
    case("dynamic-repeat-overrun", dynamic(overrun=True).finish(), b"A", zresult="reject", seven_pass=False)

    seed = b"".join(hashlib.sha256(n.to_bytes(4, "little")).digest() for n in range(2048))
    assert len(seed) == 65536
    base_deflate = Bits()
    base_deflate.stored(seed[:32768], False)
    base_deflate.block(True, 1)
    base_deflate.fixed(257)
    base_deflate.code(29, 5)
    base_deflate.field(8191, 13)
    base_deflate.fixed(256)
    case("deflate-distance-32768", base_deflate.finish(), seed[:32768] + seed[:3])

    for code, base in ((30, 32769), (31, 49153)):
        for extra in (0, 16383):
            bits = Bits()
            bits.stored(seed[:-1], False)
            bits.stored(seed[-1:], False)
            bits.block(True, 1)
            bits.fixed(257)
            bits.code(code, 5)
            bits.field(extra, 14)
            bits.fixed(256)
            offset = len(seed) - (base + extra)
            expected = seed + seed[offset:offset + 3]
            case(f"deflate64-distance-{base + extra}", bits.finish(), expected, method=DEFLATE64, zresult="reject")
            if extra == 16383:
                case(f"deflate-reject-distance-code-{code}", bits.finish(), expected, zresult="reject", seven_pass=False)

    dyn64 = Bits()
    dyn64.stored(seed[:-1], False)
    dyn64.stored(seed[-1:], False)
    dyn64.block(True, 2)
    dyn64.field(1, 5)  # 258 literal/length symbols through length code 257
    dyn64.field(31, 5)  # 32 distance symbols through code 31
    dyn64.field(14, 4)
    for symbol in CL_ORDER[:18]:
        dyn64.field({0: 2, 1: 2, 18: 1}.get(symbol, 0), 3)
    for count in (138, 118):
        dyn64.code(0, 1)
        dyn64.field(count - 11, 7)
    dyn64.code(3, 2)  # EOB width 1
    dyn64.code(3, 2)  # length symbol 257 width 1
    dyn64.code(0, 1)  # 31 omitted distance symbols
    dyn64.field(31 - 11, 7)
    dyn64.code(3, 2)  # distance code 31 width 1
    dyn64.code(1, 1)  # length 3
    dyn64.code(0, 1)  # distance code 31
    dyn64.field(16383, 14)  # distance 65536
    dyn64.code(0, 1)  # EOB
    case("deflate64-dynamic-distance-65536", dyn64.finish(0xff), seed + seed[:3], method=DEFLATE64, zresult="reject")

    for extra in (0, 65535):
        bits = Bits()
        bits.block(True, 1)
        bits.fixed(90)
        bits.fixed(285)
        bits.field(extra, 16)
        bits.code(0, 5)
        bits.fixed(256)
        expected = b"Z" * (1 + 3 + extra)
        case(f"deflate64-length-{3 + extra}", bits.finish(), expected, method=DEFLATE64, zresult="reject")
        if not extra:
            case("deflate-length-285-is-not-deflate64", bits.finish(), expected, zresult="reject", seven_pass=False)

    # Standard Deflate code 285 has no extra length bits and duplicates exactly 258 bytes.
    bits = Bits()
    bits.block(True, 1)
    bits.fixed(90)
    bits.fixed(285)
    bits.code(0, 5)
    bits.fixed(256)
    case("deflate-length-258", bits.finish(), b"Z" * 259)
    case("deflate64-reject-ordinary-length-285", bits.finish(), b"Z" * 259, method=DEFLATE64, seven_pass=False)

    (FIXTURES / "synthetic-seed.bin").write_bytes(seed)
    (FIXTURES / "fixed-cross-block-expected.bin").write_bytes(b"A" * 10)
    payloads = [("a.bin", (b"native solid substream and shared dictionary\n" * 193) + bytes(range(251))),
                ("b.bin", (b"native solid substream and shared dictionary\n" * 303) + b"end")]
    facts: list[str] = []
    for method in ("Deflate", "Deflate64"):
        facts.append(inspect_native(f"native-solid-{method.lower()}.7z", method, payloads))
        (ROOT / "native-evidence.txt").write_text("\n".join(facts) + "\n", encoding="utf-8")
    for entry, data in payloads:
        (FIXTURES / ("native-" + entry)).write_bytes(data)
    far = [("far-a.bin", seed[:8192]), ("far-b.bin", seed[8192:49152] + seed[:8192])]
    facts.append(inspect_native("native-far-deflate64.7z", "Deflate64", far))
    for entry, data in far:
        (FIXTURES / ("native-" + entry)).write_bytes(data)

    second = run_seven("t", "-bsp0", "fixed-cross-block-bad-substream.7z", "a.bin")
    (ROOT / "native-evidence.txt").write_text("\n".join(facts) +
        f"\n7zz selected only a.bin with wrong sibling b.bin CRC: exit {second.returncode}.\n", encoding="utf-8")
    files = sorted(path for path in FIXTURES.iterdir() if path.is_file())
    (ROOT / "SHA256SUMS").write_text("".join(
        f"{hashlib.sha256(path.read_bytes()).hexdigest()}  fixtures/{path.name}\n" for path in files), encoding="utf-8")


if __name__ == "__main__":
    main()
