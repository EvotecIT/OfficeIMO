"""Author bounded solid 7z wire fixtures and compare independent public decoder APIs."""
from __future__ import annotations

import hashlib
import json
import lzma
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import zlib

if not __debug__:
    raise SystemExit("Fixture replay requires Python assertions. Run with python3 -E -B.")

ROOT = Path(__file__).resolve().parent
SEVEN = ROOT.parent / "officeimo-archives-4-readiness/rar-tools/7zz"
if len(sys.argv) > 1:
    SEVEN = Path(sys.argv[1])
    if not SEVEN.is_absolute() and SEVEN.name != sys.argv[1]:
        SEVEN = SEVEN.resolve()
EXT = Path(sys.argv[2]) if len(sys.argv) > 2 else ROOT / "tools/lzma1ext"
FIXTURES = ROOT / "fixtures"
NATIVE = ROOT / "native"
MAGIC = bytes.fromhex("377abcaf271c0004")
METHODS = {"Copy": b"\x00", "LZMA": b"\x03\x01\x01", "LZMA2": b"\x21"}
SAMPLE = b"".join(hashlib.sha256(i.to_bytes(4, "little")).digest() for i in range(96))
MIXED = [
    ("a-first.bin", SAMPLE),
    ("b-empty.bin", b""),
    ("tree", None),
    ("tree/c-next.bin", SAMPLE + b" next file\n"),
    ("d-empty.bin", b""),
    ("z-final.bin", bytes(range(19))),
]
RAW = b"".join(data for _, data in MIXED if data)
EMPTY = [MIXED[i] for i in (1, 2, 4)]
CONTROLS: list[dict] = []
OBSERVED: list[dict] = []


def crc(data: bytes) -> int:
    return zlib.crc32(data)


def number(n: int) -> bytes:
    for count in range(8):
        if n < 1 << (7 * (count + 1)):
            prefix = 0xff ^ ((1 << (8 - count)) - 1)
            return bytes((prefix | (n >> (8 * count)),)) + (n & ((1 << (8 * count)) - 1)).to_bytes(count, "little")
    return b"\xff" + n.to_bytes(8, "little")


def flags(items: list[bool]) -> bytes:
    return bytes(sum(int(value) << (7 - offset) for offset, value in enumerate(items[base:base + 8]))
                 for base in range(0, len(items), 8))


def prop(nid: int, data: bytes) -> bytes:
    return bytes((nid,)) + number(len(data)) + data


def single_digest(data: bytes, bad: bool = False) -> bytes:
    return b"\x0a\x01" + struct.pack("<I", crc(data) ^ bad)


def lzma1_props(dictionary: int, lc: int = 3, lp: int = 0, pb: int = 2) -> bytes:
    return bytes(((pb * 5 + lp) * 9 + lc,)) + struct.pack("<I", dictionary)


def archive(entries: list[tuple[str, bytes | None]], method: str, props: bytes, packed: bytes,
            *, pack_crc: bool | None = False, folder_crc: bool | None = False,
            bad_sub: int = -1, include_substreams: bool = True) -> bytes:
    streams = [data for _, data in entries if data]
    empty = [data for _, data in entries if not data]
    header = bytearray(b"\x01")
    if streams:
        decoded = b"".join(streams)
        header += b"\x04\x06\x00\x01\x09" + number(len(packed))
        if pack_crc is not None:
            header += single_digest(packed, pack_crc)
        method_id = METHODS[method]
        flags_byte = len(method_id) | (0x20 if props else 0)
        header += b"\x00\x07\x0b\x01\x00\x01" + bytes((flags_byte,)) + method_id
        if props:
            header += number(len(props)) + props
        header += b"\x0c" + number(len(decoded))
        if folder_crc is not None:
            header += single_digest(decoded, folder_crc)
        header += b"\x00"
        if include_substreams:
            header += b"\x08"
            if len(streams) > 1:
                header += b"\x0d" + number(len(streams)) + b"\x09"
                header += b"".join(number(len(data)) for data in streams[:-1])
            if len(streams) > 1 or folder_crc is None:
                header += b"\x0a\x01" + b"".join(
                    struct.pack("<I", crc(data) ^ (index == bad_sub)) for index, data in enumerate(streams))
            header += b"\x00"
        header += b"\x00"
    else:
        assert not packed

    header += b"\x05" + number(len(entries))
    if empty:
        header += prop(0x0e, flags([not data for _, data in entries]))
        header += prop(0x0f, flags([data is not None for data in empty]))
    header += prop(0x11, b"\x00" + "".join(name + "\0" for name, _ in entries).encode("utf-16le"))
    header += b"\x00\x00"

    start = struct.pack("<QQI", len(packed), len(header), crc(header))
    return MAGIC + struct.pack("<I", crc(start)) + start + packed + header


class Read:
    def __init__(self, data: bytes):
        self.data = data
        self.at = 0

    def bytes(self, count: int) -> bytes:
        prior = self.at
        self.at += count
        assert self.at <= len(self.data), (self.at, len(self.data))
        return self.data[prior:self.at]

    def byte(self) -> int:
        return self.bytes(1)[0]

    def expect(self, hex_bytes: str) -> None:
        expected = bytes.fromhex(hex_bytes)
        actual = self.bytes(len(expected))
        assert actual == expected, (self.at, actual.hex(), hex_bytes)

    def number(self) -> int:
        first = self.byte()
        mask = 0x80
        for n in range(8):
            if not first & mask:
                return ((first & (mask - 1)) << (8 * n)) | int.from_bytes(self.bytes(n), "little")
            mask >>= 1
        return int.from_bytes(self.bytes(8), "little")

    def flags(self, count: int) -> list[bool]:
        values = self.bytes((count + 7) // 8)
        return [bool(values[i // 8] & (0x80 >> (i % 8))) for i in range(count)]

    def digests(self, count: int) -> list[int | None]:
        present = [True] * count if self.byte() else self.flags(count)
        return [int.from_bytes(self.bytes(4), "little") if exists else None for exists in present]

    def done(self) -> None:
        assert self.at == len(self.data), (self.at, len(self.data))


def parse(blob: bytes) -> tuple[list[dict], list[tuple[str, str]], str]:
    assert blob[:6] == MAGIC[:6] and struct.unpack_from("<I", blob, 8)[0] == crc(blob[12:32])
    header_pos, header_len, stored_crc = struct.unpack_from("<QQI", blob, 12)
    header = blob[32 + header_pos:]
    assert len(header) == header_len and crc(header) == stored_crc
    read = Read(header)
    read.expect("01")
    folders = []
    first = read.byte()
    if first == 4:
        read.expect("06")
        pack_pos = read.number()
        pack_count = read.number()
        read.expect("09")
        lengths = [read.number() for _ in range(pack_count)]
        item = read.byte()
        pack_crcs = read.digests(pack_count) if item == 10 else [None] * pack_count
        if item == 10:
            item = read.byte()
        assert item == 0
        read.expect("070b")
        assert read.number() == pack_count
        read.expect("00")
        packed_offset = 32 + pack_pos
        for size, checksum in zip(lengths, pack_crcs):
            assert read.number() == 1
            shape = read.byte()
            assert shape in (0x01, 0x21, 0x23)
            method_id = read.bytes(shape & 15)
            method = next(k for k, v in METHODS.items() if v == method_id)
            attrs = read.bytes(read.number()) if shape & 0x20 else b""
            packed = blob[packed_offset:packed_offset + size]
            assert packed_offset + size <= 32 + header_pos and len(packed) == size
            packed_offset += size
            folders.append({"method": method, "properties": attrs, "packed": packed, "packed_crc": checksum})
        read.expect("0c")
        for folder in folders:
            folder["size"] = read.number()
        item = read.byte()
        unpack_crcs = read.digests(pack_count) if item == 10 else [None] * pack_count
        for folder, checksum in zip(folders, unpack_crcs):
            folder["folder_crc"] = checksum
        if item == 10:
            item = read.byte()
        assert item == 0

        item = read.byte()
        counts = [1] * pack_count
        if item == 8:
            prop_id = read.byte()
            if prop_id == 13:
                counts = [read.number() for _ in folders]
                prop_id = read.byte()
            has_sizes = prop_id == 9
            for folder, count in zip(folders, counts):
                assert count >= 1 and (count == 1 or has_sizes)
                sizes = [read.number() for _ in range(count - 1)]
                sizes.append(folder["size"] - sum(sizes))
                assert min(sizes) >= 0
                folder["sizes"] = sizes
            if has_sizes:
                prop_id = read.byte()
            digest_count = sum(count for folder, count in zip(folders, counts)
                               if count != 1 or folder["folder_crc"] is None)
            digests = iter(read.digests(digest_count) if prop_id == 10 else [None] * digest_count)
            if prop_id == 10:
                prop_id = read.byte()
            assert prop_id == 0
            for folder, count in zip(folders, counts):
                checksum = folder["folder_crc"]
                folder["member_crcs"] = [checksum] if count == 1 and checksum is not None else [
                    next(digests) for _ in range(count)]
            item = read.byte()
        else:
            for folder in folders:
                folder["sizes"] = [folder["size"]]
                folder["member_crcs"] = [folder["folder_crc"]]
        assert item == 0
        first = read.byte()
    assert first == 5
    entries = read.number()
    file_props = {}
    file_field_order = []
    while (item := read.byte()) != 0:
        field = read.bytes(read.number())
        file_field_order.append(item)
        if item == 0x19:   # Native writers can put more than one dummy record in FilesInfo.
            continue
        assert item not in file_props, f"repeated FilesInfo property {item:02x}"
        file_props[item] = field
    read.expect("00")
    read.done()
    name = Read(file_props[0x11])
    name.expect("00")
    names = name.bytes(len(name.data)-1).decode("utf-16le").split("\0")
    assert len(names) == entries + 1 and names[-1] == ""
    isempty = Read(file_props[0x0e]).flags(entries) if 0x0e in file_props else [False] * entries
    empty_files = iter(Read(file_props[0x0f]).flags(sum(isempty)) if 0x0f in file_props else [False] * sum(isempty))
    return folders, [(item.replace("\\", "/"), "file" if not empty else "empty" if next(empty_files) else "directory")
                     for item, empty in zip(names, isempty)], ",".join(f"{key:02x}" for key in file_field_order)


def c_call(action: str, marker: str, dictionary: int, lc: int, lp: int, pb: int,
           data: bytes, expected: int) -> tuple[bool, bytes, str]:
    with tempfile.TemporaryDirectory(dir=ROOT) as task:
        source, destination = Path(task) / "in.bin", Path(task) / "out.bin"
        source.write_bytes(data)
        result = subprocess.run((EXT, action, marker, str(dictionary), str(lc), str(lp), str(pb),
                                 source, destination, str(expected)), capture_output=True)
        if result.returncode not in (0, 1) or result.stderr:
            detail = (result.stdout + result.stderr).decode(errors="replace").strip()
            raise RuntimeError(f"liblzma fixture oracle {action} failed (exit {result.returncode}): {detail}")
        return result.returncode == 0, destination.read_bytes() if result.returncode == 0 else b"", result.stdout.decode().strip()


def lzma1_encode(marker: str, dictionary: int, lc: int, lp: int, pb: int, data: bytes) -> bytes:
    ok, packed, _ = c_call("encode", marker, dictionary, lc, lp, pb, data, len(data))
    assert ok
    return packed


def dictionary2(code: int) -> int:
    if code > 40:
        raise ValueError("reserved LZMA2 dictionary property")
    return 0xffffffff if code == 40 else (2 | (code & 1)) << (code // 2 + 11)


def decode_folder(folder: dict) -> tuple[bytes, dict]:
    method, props, packed, size = (folder[k] for k in ("method", "properties", "packed", "size"))
    if folder["packed_crc"] is not None and crc(packed) != folder["packed_crc"]:
        raise ValueError("packed CRC mismatch")
    observation = {"method": method, "properties": props.hex(), "packed": len(packed), "unpacked": size,
                   "substreams": folder["sizes"], "packed_crc": folder["packed_crc"],
                   "folder_crc": folder["folder_crc"], "member_crcs": folder["member_crcs"]}
    if method == "Copy":
        assert not props
        decoded = packed
    elif method == "LZMA":
        assert len(props) == 5 and props[0] < 225
        lc, lp, pb = props[0] % 9, props[0] // 9 % 5, props[0] // 45
        dictionary = int.from_bytes(props[1:], "little")
        assert dictionary <= 64 * 1024 * 1024 and lc + lp <= 4
        ok, decoded, result = c_call("decode", "allow", dictionary, lc, lp, pb, packed, size)
        if not ok:
            raise ValueError("LZMA1 exact decode: " + result)
        absent, raw, _ = c_call("decode", "absent", dictionary, lc, lp, pb, packed, size)
        if absent:
            assert raw == decoded
        # FORMAT_ALONE supplies the size that the 7z folder carries separately. Its decoder narrows the
        # permitted dictionary spellings, so round the wrapper's dictionary up without changing the 7z property.
        alone_dictionary = 1 << (max(4096, dictionary) - 1).bit_length()
        py_alone = lzma.LZMADecompressor(format=lzma.FORMAT_ALONE)
        assert py_alone.decompress(lzma1_props(alone_dictionary, lc, lp, pb) + struct.pack("<Q", size) + packed) == decoded
        assert py_alone.eof and not py_alone.unused_data

        py_raw = lzma.LZMADecompressor(format=lzma.FORMAT_RAW,
            filters=[{"id": lzma.FILTER_LZMA1, "dict_size": max(4096, dictionary), "lc": lc, "lp": lp, "pb": pb}])
        try:
            raw_output = py_raw.decompress(packed)
            if not absent:
                assert py_raw.eof and not py_raw.unused_data and raw_output == decoded
            raw_status = f"output={len(raw_output)}, eof={py_raw.eof}"
        except lzma.LZMAError as error:
            assert absent
            raw_status = str(error)
        observation.update(dictionary=dictionary, lc=lc, lp=lp, pb=pb, EOPM=not absent, liblzma=result,
                           python_unknown_size=raw_status)
    else:
        assert len(props) == 1
        dictionary = dictionary2(props[0])
        assert dictionary <= 64 * 1024 * 1024
        py = lzma.LZMADecompressor(format=lzma.FORMAT_RAW, filters=[{"id": lzma.FILTER_LZMA2, "dict_size": dictionary}])
        decoded = py.decompress(packed)
        if not py.eof or py.unused_data:
            raise ValueError(f"LZMA2 exact decode: eof={py.eof}, unused={len(py.unused_data)}")
        observation.update(dictionary=dictionary, terminator=packed[-1])
    if len(decoded) != size:
        raise ValueError("decoded size mismatch")
    if folder["folder_crc"] is not None and crc(decoded) != folder["folder_crc"]:
        raise ValueError("folder CRC mismatch")
    offset = 0
    for length, checksum in zip(folder["sizes"], folder["member_crcs"]):
        if checksum is not None and crc(decoded[offset:offset+length]) != checksum:
            raise ValueError("substream CRC mismatch")
        offset += length
    assert offset == len(decoded)
    return decoded, observation


def independent(path: Path, expected: list[tuple[str, bytes | None]]) -> dict:
    folders, table, ordering = parse(path.read_bytes())
    all_decoded = [decode_folder(folder) for folder in folders]
    streams = []
    for folder, (decoded, _) in zip(folders, all_decoded):
        position = 0
        for length in folder["sizes"]:
            streams.append(decoded[position:position + length])
            position += length
    source = dict(expected)
    actual = []
    for name, kind in table:
        if kind == "file":
            actual.append((name, streams.pop(0)))
        else:
            actual.append((name, None if kind == "directory" else b""))
    assert not streams and dict(actual) == source, (table, list(source))
    return {"archive": path.name, "files_info_fields": ordering, "file_table": table,
            "folders": [observation for _, observation in all_decoded]}


def seven(*args, cwd=FIXTURES) -> subprocess.CompletedProcess:
    return subprocess.run((SEVEN, *args), cwd=cwd, capture_output=True, check=False)


def vendor_check(path: Path, expected: list[tuple[str, bytes | None]]) -> None:
    result = seven("t", "-bsp0", path)
    assert result.returncode == 0, (path, result.stdout, result.stderr)
    with tempfile.TemporaryDirectory(dir=ROOT) as stage:
        out = Path(stage)
        result = seven("x", "-bsp0", "-y", "-o" + stage, path)
        assert result.returncode == 0, (path, result.stdout, result.stderr)
        observed = {item.relative_to(out).as_posix(): None if item.is_dir() else item.read_bytes()
                    for item in out.rglob("*")}
        assert observed == dict(expected), (path, list(observed), list(dict(expected)))


def store_positive(name: str, expected: list[tuple[str, bytes | None]], method: str,
                   properties: bytes, packed: bytes, **options) -> dict:
    path = FIXTURES / (name + ".7z")
    first = archive(expected, method, properties, packed, **options)
    assert first == archive(list(expected), method, properties, bytes(packed), **options)
    path.write_bytes(first)
    vendor_check(path, expected)
    observation = independent(path, expected)
    assert [row[0] for row in observation["file_table"]] == [row[0] for row in expected]
    if expected == MIXED:
        chosen = "tree/c-next.bin"
        selected = seven("x", "-so", "-bsp0", path, chosen)
        assert selected.returncode == 0 and selected.stdout == dict(expected)[chosen]
    OBSERVED.append(observation)
    return observation


def store_negative(name: str, method: str, props: bytes, packed: bytes, reason: str,
                   entries: list[tuple[str, bytes | None]] = MIXED, **kwargs) -> None:
    path = FIXTURES / (name + ".7z")
    path.write_bytes(archive(entries, method, props, packed, **kwargs))
    failure = None
    try:
        independent(path, entries)
    except (ValueError, lzma.LZMAError) as error:
        failure = str(error)
    assert failure is not None and reason in failure, (name, failure, reason)
    run = seven("t", "-bsp0", path)
    text = (run.stdout + run.stderr).decode(errors="replace")
    diagnostics = [line.strip() for line in text.splitlines() if "ERROR" in line or "WARNING" in line]
    rejection = run.returncode == 2 and any(line.startswith((
        "ERROR: Data Error :", "ERROR: Unsupported Method :", "ERROR: CRC Failed :")) for line in diagnostics)
    if run.returncode != 0 and not rejection:
        raise RuntimeError(f"7-Zip fixture oracle failed for {path.name} (exit {run.returncode}): {text.strip()}")
    CONTROLS.append({"archive": path.name, "independent_error": failure, "seven_exit": run.returncode,
                     "seven_diagnostics": diagnostics})


def native(name: str, method: str, expected: list[tuple[str, bytes | None]]) -> dict:
    path = FIXTURES / (name + ".7z")
    path.unlink(missing_ok=True)
    inputs = [item for item, _ in reversed(expected) if "/" not in item]
    with tempfile.TemporaryDirectory(dir=NATIVE) as task:
        for item, data in expected:
            where = Path(task) / item
            where.parent.mkdir(exist_ok=True, parents=True)
            if data is None:
                where.mkdir(exist_ok=True)
            else:
                where.write_bytes(data)
            where.chmod(0o777)  # Match the recorded fixture attributes across scratch filesystems.
        output = seven("a", "-t7z", "-m0=" + method, "-ms=on", "-mhc=off",
                       "-mtm=off", "-mtc=off", "-mta=off", "-mmt=1", "-bsp0", path, *inputs, cwd=Path(task))
    assert output.returncode == 0, (name, output.stdout, output.stderr)
    vendor_check(path, expected)
    result = independent(path, expected)
    result["native_inputs"] = inputs
    OBSERVED.append(result)
    return result


def main():
    FIXTURES.mkdir(exist_ok=True)
    NATIVE.mkdir(exist_ok=True)
    (FIXTURES / "joined.bin").write_bytes(RAW)
    for name, data in MIXED:
        if data:
            (FIXTURES / (Path(name).name + ".expected")).write_bytes(data)

    store_positive("hand-solid-copy", MIXED, "Copy", b"", RAW)
    no_eopm = lzma1_encode("absent", 4096, 3, 0, 2, RAW)
    eopm = lzma1_encode("present", 4096, 3, 0, 2, RAW)
    standard = lzma1_props(4096)
    (FIXTURES / "hand-lzma1-without-eopm.raw").write_bytes(no_eopm)
    (FIXTURES / "hand-lzma1-with-eopm.raw").write_bytes(eopm)
    assert no_eopm != eopm
    assert not store_positive("hand-solid-lzma1-no-eopm", MIXED, "LZMA", standard, no_eopm)["folders"][0]["EOPM"]
    assert store_positive("hand-solid-lzma1-eopm", MIXED, "LZMA", standard, eopm)["folders"][0]["EOPM"]
    separate_total = sum(len(lzma1_encode("absent", 4096, 3, 0, 2, data)) for _, data in MIXED if data)
    assert len(no_eopm) * 1.5 < separate_total

    for d in (0, 4095, 6000, 65536):
        store_positive(f"hand-lzma1-dictionary-{d}", MIXED, "LZMA", lzma1_props(d), no_eopm)
    model = (2, 1, 1)
    nondefault = lzma1_encode("absent", 6144, *model, RAW)
    store_positive("hand-lzma1-model-2-1-1", MIXED, "LZMA", lzma1_props(6144, *model), nondefault)

    lzma2_data = lzma.compress(RAW, format=lzma.FORMAT_RAW, filters=[{"id": lzma.FILTER_LZMA2, "dict_size": 4096}])
    (FIXTURES / "hand-lzma2.raw").write_bytes(lzma2_data)
    store_positive("hand-solid-lzma2", MIXED, "LZMA2", b"\x00", lzma2_data)
    store_positive("hand-lzma2-dictionary-6144", MIXED, "LZMA2", b"\x01", lzma2_data)
    single = lzma1_encode("absent", 4096, 3, 0, 2, SAMPLE)
    store_positive("hand-lzma1-single", [MIXED[0], MIXED[1]], "LZMA", standard, single, include_substreams=False)
    store_positive("hand-lzma1-single-inherited-crc", [MIXED[0], MIXED[1]], "LZMA", standard, single)
    store_positive("hand-all-empty", EMPTY, "Copy", b"", b"")
    store_positive("hand-solid-lzma1-only-member-crcs", MIXED, "LZMA", standard, no_eopm,
                   pack_crc=None, folder_crc=None)

    for name, method, attrs, payload in (("lzma1-no-eopm", "LZMA", standard, no_eopm),
                                          ("lzma1-eopm", "LZMA", standard, eopm),
                                          ("lzma2", "LZMA2", b"\x00", lzma2_data)):
        for edge, altered in (("one-tail-zero", payload + b"\x00"), ("truncated-last-byte", payload[:-1]),
                              ("second-raw-stream", payload + payload)):
            store_negative(f"negative-{name}-{edge}", method, attrs, altered, "exact decode")
    store_negative("negative-lzma2-dictionary-reserved", "LZMA2", b"\x29", lzma2_data, "reserved")
    last_name, last_data = MIXED[-1]
    store_negative("negative-lzma1-output-short", "LZMA", standard, no_eopm, "LZMA1 exact decode",
                   entries=MIXED[:-1] + [(last_name, last_data[:-7])])
    store_negative("negative-lzma1-output-long", "LZMA", standard, no_eopm, "LZMA1 exact decode",
                   entries=MIXED[:-1] + [(last_name, last_data + b"\0" * 8)])
    for label, kwargs, reason in (
        ("packed-crc", {"pack_crc": True}, "packed CRC"),
        ("folder-crc", {"folder_crc": True}, "folder CRC"),
        ("substream-crc", {"bad_sub": 1}, "substream CRC"),
    ):
        store_negative("negative-lzma1-" + label, "LZMA", standard, no_eopm, reason, **kwargs)

    for name, method in (("copy", "Copy"), ("lzma1", "LZMA:d=4k"), ("lzma2", "LZMA2:d=4k")):
        result = native("native-solid-" + name, method, MIXED)
        if name != "copy":
            assert len(result["folders"]) == 1
    native("native-all-empty", "LZMA:d=4k", EMPTY)
    binary_version = next(line for line in seven("i").stdout.decode(errors="replace").splitlines() if "7-Zip " in line)
    (ROOT / "observations.json").write_text(json.dumps({"python": sys.version.split()[0], "7zz": binary_version,
        "positive": OBSERVED, "controls": CONTROLS,
        "lzma1_joined_packed": len(no_eopm), "lzma1_independent_packed_sum": separate_total}, indent=2) + "\n")
    files = sorted(FIXTURES.iterdir())
    (ROOT / "SHA256SUMS").write_text("".join(
        f"{hashlib.sha256(path.read_bytes()).hexdigest()}  fixtures/{path.name}\n" for path in files))


if __name__ == "__main__":
    main()
