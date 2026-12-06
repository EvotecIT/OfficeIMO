"""Replay signed, unsigned, classic and ZIP64 descriptors around native ZIP LZMA."""

import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import struct
import subprocess
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parent
FIXTURES = ROOT.parents[2] / "Sources" / "OfficeIMO.Archives.Tests" / "Fixtures" / "IndependentLzmaContainers"
LARGE32 = 0xFFFFFFFF
LAYOUTS = (
    ("classic-unsigned", "classic", 12),
    ("offset64-classic-signed", "offset", 16),
    ("offset64-classic-unsigned", "offset", 12),
    ("offset64-wide-signed", "offset", 24),
    ("offset64-wide-unsigned", "offset", 20),
    ("entry-signed", "entry", 24),
    ("full-signed", "full", 24),
    ("full-unsigned", "full", 20),
    ("full-bad-descriptor-crc", "full", 24),
)
WIDTH_CONTROLS = (
    ("bad-classic-wide", "classic", 20),
    ("bad-zip64-classic", "entry", 12),
)


def digest(data):
    return sha256(data).hexdigest()


def member(data):
    with ZipFile(BytesIO(data)) as archive:
        info, = archive.infolist()
        plaintext = archive.read(info)
    name_size, extra_size = struct.unpack_from("<HH", data, info.header_offset + 26)
    start = info.header_offset + 30 + name_size + extra_size
    return info, plaintext, data[start:start + info.compress_size]


def with_descriptor(info, packed, profile, width, bad_crc):
    name = b"data.bin"
    flags = 8 | (info.flag_bits & 2)
    version = 63
    size_fields = profile in ("entry", "full")
    offset_only = profile == "offset"
    local_size = LARGE32 if size_fields else 0
    local_extra = struct.pack("<HHQQ", 1, 16, 0, 0) if size_fields else b""
    local = struct.pack("<I5H3I2H", 0x04034B50, version, flags, 14, 0, 0x2821, 0,
                        local_size, local_size, len(name), len(local_extra))
    descriptor = struct.pack("<IQQ" if width >= 20 else "<III",
                             info.CRC ^ int(bad_crc), len(packed), info.file_size)
    if width in (16, 24):
        descriptor = struct.pack("<I", 0x08074B50) + descriptor
    body = local + name + local_extra + packed + descriptor

    central_extra = b""
    if size_fields:
        central_extra = struct.pack("<HHQQ", 1, 16, info.file_size, len(packed))
    elif offset_only:
        central_extra = struct.pack("<HHQ", 1, 8, 0)
    central = struct.pack("<I6H3I5H2I", 0x02014B50, version, version, flags, 14, 0, 0x2821,
                          info.CRC, LARGE32 if size_fields else len(packed),
                          LARGE32 if size_fields else info.file_size, len(name), len(central_extra),
                          0, 0, 0, 0, LARGE32 if offset_only else 0) + name + central_extra
    if profile == "full":
        end64 = struct.pack("<IQHHII4Q", 0x06064B50, 44, version, version, 0, 0, 1, 1,
                            len(central), len(body))
        locator = struct.pack("<IIQI", 0x07064B50, 0, len(body) + len(central), 1)
        end = struct.pack("<I4H2IH", 0x06054B50, 0, 0, 0xFFFF, 0xFFFF, LARGE32, LARGE32, 0)
        return body + central + end64 + locator + end
    return body + central + struct.pack("<I4H2IH", 0x06054B50, 0, 0, 1, 1, len(central), len(body), 0)


def cases():
    result = {}
    for marker in ("eos", "no-eos"):
        info, plaintext, packed = member((FIXTURES / f"7zip-{marker}.zip").read_bytes())
        assert bool(info.flag_bits & 2) == (marker == "eos"), marker
        layouts = LAYOUTS + WIDTH_CONTROLS if marker == "eos" else LAYOUTS
        for label, profile, width in layouts:
            bad_crc = label.endswith("bad-descriptor-crc")
            valid = not (bad_crc or label.startswith("bad-"))
            data = with_descriptor(info, packed, profile, width, bad_crc)
            result[f"lzma-{marker}-{label}.zip"] = (data, plaintext, profile, width, valid)
    return result


def native(command, folder, plaintext):
    completed = subprocess.run(command, cwd=folder, capture_output=True, timeout=30, check=False)
    return {"exit": completed.returncode, "exact": completed.stdout == plaintext}


def observe(sevenzip, bsdtar):
    folder = FIXTURES / "Descriptors"
    samples = cases()
    assert {path.name for path in folder.glob("*.zip")} == set(samples), "descriptor fixture inventory differs"
    results = {}
    for name, (data, plaintext, profile, width, valid) in sorted(samples.items()):
        assert (folder / name).read_bytes() == data, f"fixture differs: {name}"
        with ZipFile(BytesIO(data)) as archive:
            python_exact = archive.read("data.bin") == plaintext
        seven = native([sevenzip, "x", "-so", name], folder, plaintext)
        tar = native([bsdtar, "-xOf", name], folder, plaintext)
        if valid:
            assert python_exact and seven["exact"] and tar == {"exit": 0, "exact": True}, name
            assert seven["exit"] == (2 if name == "lzma-no-eos-classic-unsigned.zip" else 0), name
        results[name] = {
            "sha256": digest(data), "plaintext_sha256": digest(plaintext),
            "header_profile": profile, "descriptor_bytes": width, "officeimo_accepts": valid,
            "python_exact": python_exact, "seven_zip": seven, "bsdtar": tar,
        }
    return {
        "seven_zip_sha256": digest(Path(sevenzip).read_bytes()),
        "bsdtar_sha256": digest(Path(bsdtar).read_bytes()),
        "cases": results,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--7zz", dest="sevenzip", required=True, help="absolute executable path")
    parser.add_argument("--bsdtar", required=True, help="absolute executable path")
    arguments = parser.parse_args()
    if not __debug__:
        parser.error("run without optimized mode so evidence assertions are enabled")
    observed = observe(arguments.sevenzip, arguments.bsdtar)
    expected = json.loads((ROOT / "descriptor-oracle.json").read_text(encoding="utf-8"))
    assert observed == expected, "descriptor oracle observations differ"
    print(f"Verified {len(observed['cases'])} descriptor fixture hashes and independent reads.")


if __name__ == "__main__":
    main()
