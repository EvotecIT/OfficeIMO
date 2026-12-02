#!/usr/bin/env python3
"""Rebuild boundary controls from the independently authored two-literal archive."""
import argparse
import hashlib
from pathlib import Path
import struct
import zlib


REFERENCE_SHA256 = "560d75444b1f1fc8b025666e8033d46f6094e263321b935ef9f6d2833ab89cdd"


def build_controls(original):
    if hashlib.sha256(original).hexdigest() != REFERENCE_SHA256:
        raise ValueError("The two-literal reference archive differs from the qualified fixture")
    file_start = 20
    header_size = struct.unpack_from("<H", original, file_start + 5)[0]
    packed_size = struct.unpack_from("<I", original, file_start + 7)[0]
    packed_start = file_start + header_size
    packed_end = packed_start + packed_size
    packed = original[packed_start:packed_end]

    def rebuild(body, *, corrupt_crc=False):
        header = bytearray(original[file_start:packed_start])
        struct.pack_into("<I", header, 7, len(body))
        if corrupt_crc:
            header[16] ^= 1
        struct.pack_into("<H", header, 0, zlib.crc32(header[2:]) & 0xFFFF)
        return original[:file_start] + header + body + original[packed_end:]

    # This retained body uses two terminal bits followed by six padding bits in its final byte.
    if packed[-1] != 0b01000000:
        raise ValueError("Unexpected terminal encoding in the retained reference")
    return {
        "literal-alternate-terminal.rar": rebuild(packed[:-1] + b"\x00"),
        "literal-bad-crc.rar": rebuild(packed, corrupt_crc=True),
        "literal-extra-packed-byte.rar": rebuild(packed + b"\x00"),
        "literal-truncated-precode.rar": rebuild(packed[:3]),
        "literal-without-footer.rar": original[:packed_end],
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    cases = build_controls(args.reference.read_bytes())
    args.output.mkdir()
    for name, archive in cases.items():
        (args.output / name).write_bytes(archive)
        print(f"{hashlib.sha256(archive).hexdigest()}  {name}")


if __name__ == "__main__":
    main()
