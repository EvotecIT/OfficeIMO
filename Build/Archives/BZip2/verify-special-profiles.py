#!/usr/bin/env python3
"""Reproduce the CRC-free 7z folder and legacy randomized container fixtures."""
import argparse
import bz2
from hashlib import sha256
from pathlib import Path
import runpy
import struct
import subprocess
import zlib


def crc_free_7z(packed, raw, u64):
    name = b"\0" + "payload.bin\0".encode("utf-16le")
    pack_info = b"\x06\x00\x01\x09" + u64(len(packed)) + b"\0"
    unpack_info = b"\x07\x0b\x01\x00\x01\x03\x04\x02\x02\x0c" + u64(len(raw)) + b"\0"
    header = b"\x01\x04" + pack_info + unpack_info + b"\x00\x05\x01\x11" + u64(len(name)) + name + b"\x00\x00"
    start = struct.pack("<QQI", len(packed), len(header), zlib.crc32(header))
    return b"\x37\x7a\xbc\xaf\x27\x1c\x00\x04" + struct.pack("<I", zlib.crc32(start)) + start + packed + header


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seven-zip", required=True, help="Path to the 7-Zip reference executable")
    args = parser.parse_args()
    root = Path(__file__).resolve().parent
    fixtures = root / "fixtures"
    helpers = runpy.run_path(str(root / "verify-fixtures.py"))
    packed = (fixtures / "reference-payload.bz2").read_bytes()
    raw = (fixtures / "payload.bin").read_bytes()
    legacy_wire = (fixtures / "legacy-randomized.bz2").read_bytes()
    legacy_plain = bz2.decompress(legacy_wire)
    examples = [
        ("crc-free-bzip2.7z", crc_free_7z(packed, raw, helpers["u64"]), raw),
        ("legacy-randomized-bzip2.zip", helpers["make_zip"](legacy_wire, legacy_plain), legacy_plain),
        ("legacy-randomized-bzip2.7z", helpers["make_7z"](legacy_wire, legacy_plain), legacy_plain),
    ]
    for filename, encoded, expected in examples:
        path = root / filename
        path.write_bytes(encoded)
        actual = subprocess.check_output([args.seven_zip, "x", "-so", str(path), "payload.bin"], timeout=30)
        if actual != expected:
            raise RuntimeError(f"Reference extraction changed the payload in {filename}")
        print(f"{sha256(encoded).hexdigest()}  {filename} (decoded SHA-256 {sha256(expected).hexdigest()})")


if __name__ == "__main__":
    main()
