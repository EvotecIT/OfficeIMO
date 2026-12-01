#!/usr/bin/env python3
"""Verify ZIP method 12 or 93 writer output using binary fields and independent readers."""

import argparse
import bz2
from hashlib import sha256
import json
import os
from pathlib import Path
import shutil
import struct
import subprocess
import sys
from tempfile import TemporaryDirectory
from zlib import crc32

if not __debug__:
    raise SystemExit("Run the replay with Python assertions enabled.")

ZIP32_MAX = (1 << 32) - 1
LARGE_SIZE = 1 << 32


def run(*arguments, input=None, timeout=30):
    return subprocess.run(arguments, input=input, capture_output=True, check=True, timeout=timeout).stdout


def tool_path(tool, path):
    if os.name == "posix" and tool.lower().endswith(".exe") and shutil.which("wslpath"):
        return run("wslpath", "-w", str(path)).decode().strip()
    return str(path)


def check_zstandard(packed):
    assert packed[:6] == bytes.fromhex("28 b5 2f fd 04 30")
    cursor = 6
    while True:
        assert cursor + 3 <= len(packed) - 4
        header = int.from_bytes(packed[cursor:cursor + 3], "little")
        kind = (header >> 1) & 3
        assert kind != 3
        cursor += 3 + (1 if kind == 1 else header >> 3)
        if header & 1:
            assert cursor + 4 == len(packed)
            return


def check_bzip2(packed, raw_size, crc, payload):
    assert packed[:4] == b"BZh1"
    codec = bz2.BZ2Decompressor()
    if payload is not None:
        assert codec.decompress(packed) == payload
    else:
        decoded, calculated, supplied = 0, 0, packed
        while not codec.eof:
            output = codec.decompress(supplied, 1024 * 1024)
            supplied = b""
            decoded += len(output)
            calculated = crc32(output, calculated)
            assert decoded <= raw_size
            assert codec.eof or not codec.needs_input
        assert (decoded, calculated) == (raw_size, crc)
    assert codec.eof and not codec.unused_data


def check_layout(archive, expected, descriptors, large, zstd):
    data = archive.read_bytes()
    end = len(data) - 22
    signature, disk, directory_disk, disk_count, count, size, central, comment = struct.unpack_from("<I4H2IH", data, end)
    assert (signature, disk, directory_disk, disk_count, count, comment) == (0x06054B50, 0, 0, len(expected), len(expected), 0)
    assert central + size == end
    central_cursor, local_cursor = central, 0
    members = []
    for (name, method, raw_size, crc, payload) in expected:
        central_fields = struct.unpack_from("<I6H3I5H2I", data, central_cursor)
        (signature, made, needed, flags, actual_method, time, date, central_crc, central_packed, central_raw,
         name_length, extra_length, comment_length, disk, internal_attributes, _, local) = central_fields
        assert (signature, made, disk, local, actual_method) == (0x02014B50, 0x033f, 0, local_cursor, method)
        assert (comment_length, internal_attributes) == (0, 0)
        name_bytes = name.encode("utf-8")
        central_name = central_cursor + 46
        assert data[central_name:central_name + name_length] == name_bytes
        central_extra = central_name + name_length
        central_cursor = central_extra + extra_length
        if large:
            assert (central_raw, central_packed, extra_length) == (ZIP32_MAX, ZIP32_MAX, 20)
            tag, field_length, central_raw, central_packed = struct.unpack_from("<2H2Q", data, central_extra)
            assert (tag, field_length) == (1, 16)
        else:
            assert extra_length == 0
        assert (central_crc, central_raw) == (crc, raw_size)

        streamed = descriptors and not name.endswith("/")
        wanted_flags = (8 if streamed else 0) | (0x800 if not name_bytes.isascii() else 0)
        wanted_version = {12: 46, 93: 63}.get(method, 20 if method == 8 or name.endswith("/") else 10)
        assert (needed, flags) == (wanted_version, wanted_flags)
        local_fields = struct.unpack_from("<I5H3I2H", data, local)
        assert local_fields[:6] == (0x04034B50, needed, flags, method, time, date)
        local_crc, local_packed, local_raw, local_name_length, local_extra_length = local_fields[6:]
        assert data[local + 30:local + 30 + local_name_length] == name_bytes
        local_extra = local + 30 + local_name_length
        if large:
            assert (local_raw, local_packed, local_extra_length) == (ZIP32_MAX, ZIP32_MAX, 20)
            tag, field_length, local_raw, local_packed = struct.unpack_from("<2H2Q", data, local_extra)
            assert (tag, field_length) == (1, 16)
        else:
            assert local_extra_length == 0
        assert (local_crc, local_packed, local_raw) == (
            (0, 0, 0) if streamed else (central_crc, central_packed, central_raw)
        )
        start = local_extra + local_extra_length
        frame_end = start + central_packed
        assert frame_end <= central
        packed = data[start:frame_end]
        if method == 12:
            check_bzip2(packed, raw_size, crc, payload)
        elif method == 93:
            check_zstandard(packed)
            if large:
                run(zstd, "-qt", input=packed, timeout=180)
            else:
                assert run(zstd, "-qdc", input=packed) == payload
        if method == 0:
            assert packed == payload
        local_cursor = frame_end
        if streamed:
            layout = "<IIQQ" if large else "<IIII"
            assert struct.unpack_from(layout, data, frame_end) == (0x08074B50, crc, len(packed), raw_size)
            local_cursor += struct.calcsize(layout)
        members.append({"name": name, "method": method, "version_needed": needed, "flags": flags, "crc32": crc,
                        "packed_bytes": len(packed), "decoded_bytes": raw_size, "packed_sha256": sha256(packed).hexdigest(),
                        "descriptor_bytes": local_cursor - frame_end, "zip64_member": large})
    assert (local_cursor, central_cursor) == (central, end)
    return {"archive_sha256": sha256(data).hexdigest(), "members": members}


PYTHON_VERIFY = """
import hashlib, json, sys, zipfile
method = int(sys.argv[2])
assert (zipfile.ZIP_BZIP2 if method == 12 else zipfile.ZIP_ZSTANDARD) == method
with zipfile.ZipFile(sys.argv[1]) as archive:
    result = {}
    for entry in archive.infolist():
        if entry.is_dir():
            result[entry.filename] = None
            continue
        digest, size = hashlib.sha256(), 0
        with archive.open(entry) as stream:
            while chunk := stream.read(1024 * 1024):
                digest.update(chunk)
                size += len(chunk)
        result[entry.filename] = [size, digest.hexdigest()]
print(json.dumps(result))
"""


def qualify(archive, expected, wanted, args, descriptors, large=False):
    result = check_layout(archive, expected, descriptors, large, args.zstd)
    run(args.seven_zip, "t", tool_path(args.seven_zip, archive), timeout=180)
    result["seven_zip_verified"] = True
    observed = json.loads(run(args.python_reader, "-I", "-c", PYTHON_VERIFY,
                              tool_path(args.python_reader, archive), "12" if args.bzip2 else "93", timeout=180))
    assert observed == wanted
    result["python_verified"] = True
    if args.bzip2:
        run(args.unzip, "-t", tool_path(args.unzip, archive), timeout=180)
        result["infozip_verified"] = True
    if not large:
        with TemporaryDirectory(dir=archive.parent) as temp:
            folder = Path(temp)
            run(args.bsdtar, "-xf", tool_path(args.bsdtar, archive), "-C", tool_path(args.bsdtar, folder))
            for name, identity in wanted.items():
                member = folder / name
                if identity is None:
                    assert member.is_dir()
                else:
                    payload = member.read_bytes()
                    assert [len(payload), sha256(payload).hexdigest()] == identity
        for name, identity in wanted.items():
            if identity is None:
                continue
            payload = run(args.seven_zip, "x", "-so", tool_path(args.seven_zip, archive), name)
            assert [len(payload), sha256(payload).hexdigest()] == identity
            if args.bzip2:
                # Exclusion avoids locale-dependent matching of the UTF-8 argument in Info-ZIP.
                selection = [name] if name.isascii() else ["-x", *(other for other in wanted if other.isascii())]
                payload = run(args.unzip, "-p", tool_path(args.unzip, archive), *selection)
                assert [len(payload), sha256(payload).hexdigest()] == identity
        result["bsdtar_verified"] = True
        result["seven_zip_exact_member_hashes"] = True
        if args.bzip2:
            result["infozip_exact_member_hashes"] = True
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive_directory", type=Path)
    parser.add_argument("--seven-zip", default="7zz")
    parser.add_argument("--bsdtar", default="bsdtar")
    parser.add_argument("--python-reader")
    parser.add_argument("--zstd", default="zstd")
    parser.add_argument("--unzip", default="unzip")
    parser.add_argument("--bzip2", action="store_true")
    parser.add_argument("--zip64", action="store_true")
    args = parser.parse_args()
    if args.python_reader is None:
        args.python_reader = sys.executable if args.bzip2 else "python3.14"
    root = args.archive_directory.resolve()
    content = (root / "expected.bin").read_bytes()
    assert content == b"Zstandard ZIP sample.\n" * 5000
    method = 12 if args.bzip2 else 93
    records = [("docs/", 0, b""), ("docs/café.txt", method, content), ("deflate.bin", 8, content),
               ("store.bin", 0, b"\x01\x02\x03"), ("known-empty.bin", 0, b""),
               ("unknown-empty.bin", method, b""), ("streamed.bin", method, content)]
    expected = [(name, method, len(payload), crc32(payload), payload) for name, method, payload in records]
    wanted = {name: None if name.endswith("/") else [len(payload), sha256(payload).hexdigest()] for name, _, payload in records}
    evidence = {}
    for route in ("staged", "direct"):
        evidence[route] = qualify(root / (route + ".zip"), expected, wanted, args, route == "direct")
    for expected_staged, expected_direct in zip(evidence["staged"]["members"], evidence["direct"]["members"]):
        assert expected_staged["packed_sha256"] == expected_direct["packed_sha256"]
    if args.zip64:
        block = bytes(1024 * 1024)
        crc, digest = 0, sha256()
        for _ in range(LARGE_SIZE // len(block)):
            crc = crc32(block, crc)
            digest.update(block)
        expected = [("zeros.bin", method, LARGE_SIZE, crc, None)]
        wanted = {"zeros.bin": [LARGE_SIZE, digest.hexdigest()]}
        for route in ("staged", "direct"):
            evidence[route + "-zip64"] = qualify(root / (route + "-zip64.zip"), expected, wanted, args,
                                                  route == "direct", large=True)
    (root / "evidence.json").write_text(json.dumps(evidence, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print("Verified", ", ".join(evidence))


if __name__ == "__main__":
    main()
