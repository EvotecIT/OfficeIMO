"""Build and inspect inert fixture data. Uses external codecs as black-box oracles."""
import argparse
import hashlib
import json
import lzma
import os
import shlex
import struct
import subprocess
import zlib
from pathlib import Path

if not __debug__:
    raise SystemExit("The fixture replay requires validation assertions to be enabled.")

ROOT = Path(__file__).resolve().parent
FIXTURES = ROOT / "fixtures"
Z_DEFAULT = "7zz"
LAYOUT = {
    "x86": ("BCJ", "03030103", "04", 1),
    "arm": ("ARM", "03030501", "07", 4),
    "arm64": ("ARM64", "0a", "0a", 4),
}
SAMPLES = {
    "x86": "90 e8 04 00 00 00 e9 fb ff ff ff 90 e8 13 57 42 23 0f 85 f8 ff ff ff 90 eb f8 90 e8 01 02 03",
    "arm": "02 00 00 eb fe ff ff eb 01 00 00 ea 01 00 00 1b 01 00 00 fa 00 00 00 eb 01 00 eb",
    "arm64": "02 00 00 94 fe ff ff 97 02 00 00 14 02 00 00 54 01 00 00 90 02 00 00 f0 e3 ff ff f0 04 00 00 10 01 00 94",
}
COMMANDS = []
COMMON = ["a", "-t7z", "-mhc=off", "-mtm=off", "-mta=off", "-mtc=off", "-mmt=1"]


def run(argv, data=None, allowed=(0,), log=True):
    if os.path.dirname(argv[0]):
        argv = [str(Path(argv[0]).resolve()), *argv[1:]]
    result = subprocess.run(argv, input=data, capture_output=True, cwd=FIXTURES)
    if log:
        source = f" [stdin sha256 {sha(data)}]" if data is not None else ""
        COMMANDS.append(f"{result.returncode}  {shlex.join(argv)}{source}")
    assert result.returncode in allowed, (argv, result.returncode, result.stdout, result.stderr)
    return result


def sha(data):
    return hashlib.sha256(data).hexdigest()


class Header:
    def __init__(self, data):
        self.data = data
        self.pos = 0

    def take(self, n):
        value = self.data[self.pos:self.pos + n]
        assert len(value) == n
        self.pos += n
        return value

    def byte(self):
        return self.take(1)[0]

    def expect(self, value):
        seen = self.byte()
        assert seen == value, (self.pos - 1, hex(seen), hex(value))

    def uint(self):
        first = self.byte()
        for extra in range(8):
            if not first & (0x80 >> extra):
                upper = first & (0x7f >> extra)
                return (upper << (8 * extra)) + int.from_bytes(self.take(extra), "little")
        return int.from_bytes(self.take(8), "little")


def uint(n):
    for extra in range(8):
        if n < (1 << (7 * (extra + 1))):
            prefix = (0xff << (8 - extra)) & 0xff
            return bytes([prefix | (n >> (8 * extra))]) + (n & ((1 << (8 * extra)) - 1)).to_bytes(extra, "little")
    return bytes([0xff]) + n.to_bytes(8, "little")


def inspect(archive):
    assert archive[:8] == bytes.fromhex("37 7a bc af 27 1c 00 04")
    assert struct.unpack_from("<I", archive, 8)[0] == zlib.crc32(archive[12:32])
    pos, length, crc = struct.unpack_from("<QQI", archive, 12)
    header = Header(archive[32 + pos:])
    assert len(header.data) == length and zlib.crc32(header.data) == crc
    for value in (1, 4, 6):
        header.expect(value)
    packpos, packcount = header.uint(), header.uint()
    header.expect(9)
    pack_sizes = [header.uint() for _ in range(packcount)]
    for value in (0, 7, 11):
        header.expect(value)
    foldercount = header.uint()
    header.expect(0)
    folders = []
    for _ in range(foldercount):
        coders = []
        input_count = output_count = 0
        for _ in range(header.uint()):
            offset = header.pos
            flags = header.byte()
            assert not flags & 0xc0
            method = header.take(flags & 0xf).hex()
            num_in, num_out = (header.uint(), header.uint()) if flags & 0x10 else (1, 1)
            properties = header.take(header.uint()).hex() if flags & 0x20 else None
            coders.append(dict(method=method, inputs=list(range(input_count, input_count + num_in)),
                               outputs=list(range(output_count, output_count + num_out)),
                               properties=properties, at=offset, until=header.pos))
            input_count += num_in
            output_count += num_out
        bonds = [(header.uint(), header.uint()) for _ in range(output_count - 1)]
        implicit = [i for i in range(input_count) if i not in {i for i, _ in bonds}]
        packed_indices = [header.uint() for _ in implicit] if len(implicit) > 1 else implicit
        assert sorted(packed_indices) == implicit
        final = {i for i in range(output_count)} - {o for _, o in bonds}
        assert len(final) == 1
        folders.append(dict(coders=coders, bonds=bonds, packed_indices=packed_indices, final=final.pop()))
    header.expect(12)
    for folder in folders:
        folder["unpack_sizes"] = [header.uint() for coder in folder["coders"] for _ in coder["outputs"]]
    packed = []
    offset = 32 + packpos
    for size in pack_sizes:
        packed.append(archive[offset:offset + size])
        offset += size
    assert offset == 32 + pos
    return dict(header_hex=header.data.hex(), folder_details=folders, packed=packed)


def xz_encoded(xz, kind, original, start=0, *opts, log=True):
    return run([xz, "-c", "-T1", "--check=crc64", f"--{kind}=start={start}", "--lzma2=dict=4KiB", *opts], original, log=log).stdout


def xz_vli(data, pos):
    value = 0
    for shift in range(0, 63, 7):
        byte = data[pos]
        pos += 1
        value |= (byte & 127) << shift
        if byte < 128:
            return value, pos
    raise AssertionError("XZ VLI exceeded limit")


def xz_blocks(data):
    """Read the published XZ container and use Python/liblzma on only the LZMA2 layer."""
    assert data[:6] == b"\xfd7zXZ\x00"
    assert data[-2:] == b"YZ"
    assert zlib.crc32(data[6:8]) == int.from_bytes(data[8:12], "little")
    footer = len(data) - 12
    assert zlib.crc32(data[footer + 4:-2]) == int.from_bytes(data[footer:footer + 4], "little")
    assert data[6:8] == data[-4:-2]
    index_size = 4 * (int.from_bytes(data[footer + 4:footer + 8], "little") + 1)
    index = data[footer - index_size:footer]
    assert index[0] == 0
    assert zlib.crc32(index[:-4]) == int.from_bytes(index[-4:], "little")
    count, i = xz_vli(index, 1)
    starts = 12
    result = []
    check_len = {0: 0, 1: 4, 4: 8, 10: 32}[data[7]]
    for _ in range(count):
        unpadded, i = xz_vli(index, i)
        unpacked, i = xz_vli(index, i)
        header_size = 4 * (data[starts] + 1)
        header = data[starts:starts + header_size]
        assert zlib.crc32(header[:-4]) == int.from_bytes(header[-4:], "little")
        flags = header[1]
        p = 2
        for present in (0x40, 0x80):
            if flags & present:
                _, p = xz_vli(header, p)
        filters = []
        for j in range((flags & 3) + 1):
            method, p = xz_vli(header, p)
            size, p = xz_vli(header, p)
            filters.append((f"{method:02x}", header[p:p + size].hex()))
            p += size
        assert filters[-1][0] == "21"
        raw = data[starts + header_size:starts + unpadded - check_len]
        properties = int(filters[-1][1], 16)
        converted = raw_lzma2(raw, properties)
        assert len(converted) == unpacked
        result.append(dict(unpack=unpacked, filters=filters, intermediate=converted))
        starts += (unpadded + 3) & ~3
    assert starts == footer - index_size
    return result


def raw_lzma2(raw, properties):
    assert properties < 40
    dictionary = (2 | (properties & 1)) << ((properties >> 1) + 11)
    decompressor = lzma.LZMADecompressor(format=lzma.FORMAT_RAW, filters=[{"id": lzma.FILTER_LZMA2, "dict_size": dictionary}])
    data = decompressor.decompress(raw)
    assert decompressor.eof and not decompressor.unused_data
    return data


def write(name, data):
    path = FIXTURES / name
    path.write_bytes(data)
    path.chmod(0o644)
    return path


def add(z, name, options, inputs):
    path = FIXTURES / name
    path.unlink(missing_ok=True)
    run([z, *COMMON, *options, name, *inputs])
    return path


def assert_7z(z, path, output=None, expected_result=0):
    test = run([z, "t", path.name], allowed=(expected_result,))
    if output is not None:
        for name, original in output.items():
            extracted = run([z, "x", "-so", path.name, name]).stdout
            assert extracted == original
    return (test.stdout + test.stderr).decode(errors="replace").strip().splitlines()


def add_observation(path):
    archive = path.read_bytes()
    info = inspect(archive)
    info["packed"] = [dict(length=len(p), hex=p.hex() if len(p) <= 256 else None, sha256=sha(p)) for p in info["packed"]]
    return info


def mutate_filter(path, name, method, properties, packed=None):
    """Re-envelope a vendor Copy+filter sample with controlled coder metadata."""
    archive = path.read_bytes()
    info = inspect(archive)
    folder, = info["folder_details"]
    assert len(folder["coders"]) == 2 and folder["coders"][0]["method"] == "00"
    handle = folder["coders"][1]
    metadata = bytes.fromhex(info["header_hex"])
    method = bytes.fromhex(method)
    replacement = bytes([len(method) | (0x20 if properties is not None else 0)]) + method
    if properties is not None:
        replacement += uint(len(properties)) + properties
    metadata = metadata[:handle["at"]] + replacement + metadata[handle["until"]:]
    if packed is None:
        packed, = info["packed"]
    assert len(packed) == len(info["packed"][0])
    start_header = struct.pack("<QQI", len(packed), len(metadata), zlib.crc32(metadata))
    return write(name, archive[:8] + struct.pack("<I", zlib.crc32(start_header)) + start_header + packed + metadata)


def raw_stream(chunks):
    return b"".join(bytes([1 if i == 0 else 2]) + (len(c) - 1).to_bytes(2, "big") + c
                    for i, c in enumerate(chunks) if c) + b"\0"


def mutate_lzma2(path, name, chunks):
    """Use published uncompressed LZMA2 chunks to force BCJ instruction splits."""
    archive = path.read_bytes()
    info = inspect(archive)
    pack, = info["packed"]
    header = bytes.fromhex(info["header_hex"])
    old = bytes([1, 4, 6, 0, 1, 9]) + uint(len(pack))
    assert header.startswith(old)
    raw = raw_stream(chunks)
    assert raw_lzma2(raw, 0) == b"".join(chunks)
    header = header[:6] + uint(len(raw)) + header[len(old):]
    start_header = struct.pack("<QQI", len(raw), len(header), zlib.crc32(header))
    return write(name, archive[:8] + struct.pack("<I", zlib.crc32(start_header)) + start_header + raw + header)


def adrp(pages, reg=1):
    """Arm ISA assembler for a single synthetic word."""
    imm = pages & 0x1fffff
    return 0x90000000 | ((imm & 3) << 29) | ((imm >> 2) << 5) | reg


def words(*values):
    return struct.pack(f"<{len(values)}I", *values)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seven", default=Z_DEFAULT, help="path to standalone 7-Zip")
    parser.add_argument("--xz", default="xz", help="path to XZ Utils")
    args = parser.parse_args()
    z, xz = args.seven, args.xz
    FIXTURES.mkdir(exist_ok=True)
    report = {"oracles": {"7zz": run([z, "i"]).stdout.decode().splitlines()[1],
                          "xz": run([xz, "--version"]).stdout.decode().strip()}}
    for kind, (method, mid, xid, alignment) in LAYOUT.items():
        original = bytes.fromhex(SAMPLES[kind])
        path = write(f"{kind}.bin", original)
        sample = {"original": original.hex()}
        report[kind] = sample
        native_copy = add(z, f"{kind}-copy.7z", [f"-m0={method}", "-m1=Copy"], [path.name])
        native_lzma2 = add(z, f"{kind}-lzma2.7z", [f"-m0={method}", "-m1=LZMA2:d=4k"], [path.name])
        for archive, compressor in ((native_copy, "00"), (native_lzma2, "21")):
            assert_7z(z, archive, {path.name: original})
            entry = add_observation(archive)
            folder, = entry["folder_details"]
            assert [c["method"] for c in folder["coders"]] == [compressor, mid]
            assert folder["bonds"] == [(1, 0)] and folder["packed_indices"] == [0] and folder["final"] == 1
            assert folder["unpack_sizes"] == [len(original), len(original)]
            assert folder["coders"][1]["properties"] is None
            sample[archive.name] = entry
        native_wire, = inspect(native_copy.read_bytes())["packed"]
        data, = inspect(native_lzma2.read_bytes())["packed"]
        dictionary_property = sample[native_lzma2.name]["folder_details"][0]["coders"][0]["properties"]
        assert raw_lzma2(data, int(dictionary_property, 16)) == native_wire
        assert native_wire != original
        sample["same_wire"] = {}
        for start in [0, 4, 0x1020, 0xfffffffc]:
            encoded = xz_encoded(xz, kind, original, start)
            xpath = write(f"{kind}-start-{start:08x}.xz", encoded)
            assert run([xz, "-dc", xpath.name]).stdout == original
            xblock, = xz_blocks(encoded)
            xp = "" if start == 0 else start.to_bytes(4, "little").hex()
            assert xblock["filters"] == [(xid, xp), ("21", "00")]
            transformed = xblock["intermediate"]
            sample["same_wire"][start] = dict(xz_property=xp, xz_intermediate=transformed.hex())
            if start == 0:
                assert transformed == native_wire
            elif kind == "arm64":
                native_offset = add(z, f"arm64-native-start-{start:08x}.7z", [f"-m0={method}:{start}", "-m1=Copy"], [path.name])
                assert_7z(z, native_offset, {path.name: original})
                entry = add_observation(native_offset)
                assert entry["folder_details"][0]["coders"][1]["properties"] == xp
                assert entry["packed"][0]["hex"] == transformed.hex()
                sample["same_wire"][start]["native_7z"] = entry
            elif start == 0x1020:
                candidate = mutate_filter(native_copy, f"{kind}-mutated-start-{start:08x}.7z", mid, bytes.fromhex(xp), transformed)
                output = run([z, "t", candidate.name], allowed=(0, 2))
                sample["same_wire"][start]["mutated_7z_exit"] = output.returncode
                stdout = (output.stdout + output.stderr).decode(errors="replace")
                assert output.returncode == 2 and "Unsupported Method" in stdout
                sample["same_wire"][start]["mutated_7z_diagnostic"] = stdout.strip().splitlines()[-12:]
        for part in (1, 2, 3, 4, 5, 7, 16):
            chunks = [native_wire[i:i + part] for i in range(0, len(native_wire), part)]
            candidate = mutate_lzma2(native_lzma2, f"{kind}-lzma2-chunk-{part}.7z", chunks)
            assert_7z(z, candidate, {path.name: original})
            sample[candidate.name] = dict(parts=list(map(len, chunks)), sha256=sha(candidate.read_bytes()))
        for prop, label in ((b"", "explicit-empty"), (b"\x00" * 4, "explicit-zero"), (b"\x03", "length-one"),
                            (b"\x03\0\0\0", "misaligned-three"), (b"\x00" * 5, "length-five")):
            altered = mutate_filter(native_copy, f"{kind}-property-{label}.7z", mid, prop)
            result = run([z, "t", altered.name], allowed=(0, 2))
            diagnostic = (result.stdout + result.stderr).decode(errors="replace")
            expected = 0 if label == "explicit-empty" or (kind == "arm64" and label == "explicit-zero") else 2
            assert result.returncode == expected
            if expected != 0:
                assert "Unsupported Method" in diagnostic
            sample[altered.name] = dict(exit=result.returncode, info=diagnostic.strip().splitlines()[-9:])
        if xid != mid:
            alias = mutate_filter(native_copy, f"{kind}-xz-method-id-in-7z.7z", xid, None)
            result = run([z, "t", alias.name], allowed=(0, 2))
            diagnostic = (result.stdout + result.stderr).decode(errors="replace")
            assert result.returncode == 2 and "Unsupported Method" in diagnostic
            sample[alias.name] = dict(exit=result.returncode, info=diagnostic.strip().splitlines()[-9:])
        if alignment > 1:
            result = run([xz, "-c", f"--{kind}=start=3", "--lzma2=dict=4KiB"], original, allowed=(1,))
            sample["xz-misaligned-cli"] = result.stderr.decode().strip()
            good = (FIXTURES / f"{kind}-start-00000004.xz").read_bytes()
            block_header_size = 4 * (good[12] + 1)
            part = bytearray(good[12:12 + block_header_size])
            assert part[2:8] == bytes([int(xid, 16), 4, 4, 0, 0, 0])
            part[4] = 3
            part[-4:] = struct.pack("<I", zlib.crc32(part[:-4]))
            invalid = write(f"{kind}-misaligned-property.xz", good[:12] + part + good[12 + block_header_size:])
            result = run([xz, "-t", invalid.name], allowed=(1,))
            sample[invalid.name] = result.stderr.decode().strip()
        encoded = xz_encoded(xz, kind, original, 4, f"--block-size={8 if alignment == 4 else 7}")
        multi = write(f"{kind}-block-resets.xz", encoded)
        assert run([xz, "-dc", multi.name]).stdout == original
        blocks = xz_blocks(encoded)
        assert len(blocks) > 1
        pos = 0
        sample[multi.name] = []
        for block in blocks:
            portion = original[pos:pos + block["unpack"]]
            solo, = xz_blocks(xz_encoded(xz, kind, portion, 4))
            assert block["intermediate"] == solo["intermediate"]
            assert block["filters"] == solo["filters"]
            sample[multi.name].append(dict(size=block["unpack"], original=portion.hex(), intermediate=block["intermediate"].hex()))
            pos += len(portion)

    original = bytes.fromhex(SAMPLES["x86"])
    for name, options in [
        ("x86-bcj2-copy.7z", ["-m0=BCJ2", "-m1=Copy", "-m2=Copy", "-m3=Copy", "-mb0:1", "-mb0s1:2", "-mb0s2:3"]),
        ("x86-bcj2-lzma.7z", ["-m0=BCJ2", "-m1=LZMA:d=4k", "-m2=LZMA:d=4k", "-m3=LZMA:d=4k", "-mb0:1", "-mb0s1:2", "-mb0s2:3"]),
        ("x86-bcj2-lzma2.7z", ["-mf=BCJ2", "-m0=LZMA2:d=4k"]),
        ("x86-lzma.7z", ["-m0=BCJ", "-m1=LZMA:d=4k"]),
        ("x86-no-filter.7z", ["-mf=off", "-m0=LZMA2:d=4k"]),
        ("x86-auto-bin.7z", ["-m0=LZMA2:d=4k"]),
        ("x86-forced-filter.7z", ["-mf=BCJ", "-m0=LZMA2:d=4k"]),
    ]:
        path = add(z, name, options, ["x86.bin"])
        assert_7z(z, path, {"x86.bin": original})
        report[name] = add_observation(path)
    for count in (1, 2, 3, 4):
        left = write("a-start.bin", original[:1 + count])
        right = write("b-end.bin", original[1 + count:])
        path = add(z, f"x86-solid-boundary-{count}.7z", ["-ms=on", "-m0=BCJ", "-m1=Copy"], [left.name, right.name])
        assert_7z(z, path, {left.name: left.read_bytes(), right.name: right.read_bytes()})
        assert inspect(path.read_bytes())["packed"] == inspect((FIXTURES / "x86-copy.7z").read_bytes())["packed"]
        report[path.name] = add_observation(path)
    # The final split originals are retained. The other cuts are the same bytes split at 2, 3 or 4.
    (ROOT / "observations.json").write_text(json.dumps(report, indent=2) + "\n")
    (ROOT / "commands.txt").write_text("\n".join(COMMANDS) + "\n")
    (ROOT / "sha256.txt").write_text("".join(f"{sha(p.read_bytes())}  fixtures/{p.name}\n" for p in sorted(FIXTURES.iterdir()) if p.is_file()))
    print(f"Recorded {len(COMMANDS)} black-box commands and {len(list(FIXTURES.iterdir()))} fixture files.")


if __name__ == "__main__":
    main()
