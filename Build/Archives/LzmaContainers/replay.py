#!/usr/bin/env python3
"""Rebuild deterministic LZMA container evidence and compare native tool outcomes."""

import argparse
import hashlib
import io
import json
import lzma
import os
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import zipfile
import zlib


ROOT = Path(__file__).resolve().parent
NAME = "sample.bin"
TIME = 946684800
PLAIN = bytes(range(251)) * 19 + b"OfficeIMO LZMA fixture\n" * 59
ENV = {**os.environ, "LC_ALL": "C.UTF-8", "TZ": "UTC", "XZ_DEFAULTS": "", "XZ_OPT": ""}


def digest(blob):
    return hashlib.sha256(blob).hexdigest()


def run(command, cwd, data=None):
    return subprocess.run(command, cwd=cwd, input=data, capture_output=True,
                          timeout=20, check=False, env=ENV)


def require(result):
    if result.returncode:
        raise RuntimeError(f"{result.args}: {result.returncode}: {result.stderr!r}")
    return result.stdout


def producer_zip(folder, sevenzip, name, method):
    require(run([sevenzip, "a", "-tzip", method, "-mtc=off", "-mta=off", "-mtm=off",
                 "-mmt=1", name, NAME], folder))
    return (folder / name).read_bytes()


def python_zip(data, *, force_zip64=False):
    output = io.BytesIO()
    item = zipfile.ZipInfo(NAME, (2000, 1, 1, 0, 0, 0))
    item.create_system = 3
    item.external_attr = 0o100644 << 16
    item.compress_type = zipfile.ZIP_LZMA
    with zipfile.ZipFile(output, "w") as archive:
        with archive.open(item, "w", force_zip64=force_zip64) as member:
            member.write(data)
    return output.getvalue()


def zip_record(data):
    if data[:4] != b"PK\x03\x04":
        raise ValueError("fixture lacks local header at zero")
    needed, flags, method, _, _, crc, packed, decoded, name, extra = struct.unpack_from(
        "<HHHHHIIIHH", data, 4)
    start = 30 + name + extra
    fields = data[30 + name:start]
    zip64 = fields[:4] == b"\x01\x00\x10\x00"
    if packed == decoded == 0xffffffff and zip64:
        decoded, packed = struct.unpack_from("<QQ", fields, 4)
    central = data.rfind(b"PK\x01\x02")
    if flags & 8:
        crc, packed, decoded = struct.unpack_from("<III", data, central + 16)
    member = data[start:start + packed]
    info = {"version_needed": needed, "flags": flags, "method": method,
            "packed": packed, "decoded": decoded, "crc32": f"{crc:08x}",
            "local_zip64_sizes": zip64,
            "central_zip64_sizes": data[central + 20:central + 28] == b"\xff" * 8,
            "zip64_end_record": data[-98:-94] == b"PK\x06\x06"}
    if method == 14 and len(member) >= 4:
        properties = struct.unpack_from("<H", member, 2)[0]
        info.update(version_bytes=list(member[:2]), properties_size=properties,
                    properties_hex=member[4:4 + min(properties, 5)].hex())
    return member, info


def alone(raw, properties, size):
    return properties + struct.pack("<Q", size) + raw


def hand_zip(member, *, data=PLAIN, flags=2, decoded=None, crc=None, zip64=False):
    name = NAME.encode("ascii")
    decoded = len(data) if decoded is None else decoded
    crc = zlib.crc32(data) if crc is None else crc
    packed = len(member)
    descriptor = b""
    extra = b""
    local_crc, local_packed, local_decoded = crc, packed, decoded
    if zip64:
        extra = struct.pack("<HHQQ", 1, 16, decoded, packed)
        local_packed = local_decoded = 0xffffffff
    if flags & 8:
        if zip64:
            raise ValueError("fixture modes use separate ZIP64 and descriptor cases")
        local_crc = local_packed = local_decoded = 0
        descriptor = struct.pack("<IIII", 0x08074b50, crc, packed, decoded)
    local = struct.pack("<IHHHHHIIIHH", 0x04034b50, 63, flags, 14, 0, 0x2821,
                        local_crc, local_packed, local_decoded, len(name), len(extra))
    body = local + name + extra + member + descriptor
    central = struct.pack("<IHHHHHHIIIHHHHHII", 0x02014b50, 0x033f, 63, flags, 14, 0,
                          0x2821, crc, 0xffffffff if zip64 else packed,
                          0xffffffff if zip64 else decoded, len(name), len(extra), 0,
                          0, 0, 0o100644 << 16, 0) + name + extra
    if zip64:
        end64 = struct.pack("<IQHHIIQQQQ", 0x06064b50, 44, 63, 63, 0, 0, 1, 1,
                            len(central), len(body))
        end64loc = struct.pack("<IIQI", 0x07064b50, 0, len(body) + len(central), 1)
        end = struct.pack("<IHHHHIIH", 0x06054b50, 0, 0, 0xffff, 0xffff,
                          0xffffffff, 0xffffffff, 0)
        return body + central + end64 + end64loc + end
    end = struct.pack("<IHHHHIIH", 0x06054b50, 0, 0, 1, 1, len(central), len(body), 0)
    return body + central + end


def build(folder, sevenzip, xz):
    source = folder / NAME
    source.write_bytes(PLAIN)
    source.chmod(0o644)
    os.utime(source, (TIME, TIME))
    native = producer_zip(folder, sevenzip, "7zip-eos.zip", "-mm=LZMA:eos=on")
    native_no_eos = producer_zip(folder, sevenzip, "7zip-no-eos.zip", "-mm=LZMA:eos=off")
    native_wide = producer_zip(folder, sevenzip, "7zip-wide-properties.zip",
                               "-mm=LZMA:lc=8:lp=4:pb=4:d=4k:eos=on")
    end, end_info = zip_record(native)
    no_end, no_end_info = zip_record(native_no_eos)
    wide, wide_info = zip_record(native_wide)
    as_python_zip = python_zip(PLAIN)
    python_segment, python_info = zip_record(as_python_zip)
    if [(item["method"], item["flags"], item["properties_size"]) for item in
            (end_info, no_end_info, wide_info, python_info)] != [(14, 2, 5), (14, 0, 5), (14, 2, 5), (14, 2, 5)]:
        raise ValueError("native output did not use the requested LZMA profiles")
    from_xz = require(run([xz, "--format=lzma", "--compress", "--stdout", "--threads=1",
                           "--lzma1=dict=64KiB,lc=2,lp=1,pb=1", "--", NAME], folder))
    from_python = lzma.compress(PLAIN, format=lzma.FORMAT_ALONE)
    empty = lzma.compress(b"", format=lzma.FORMAT_ALONE)
    empty_no_eos = bytes(5)
    no_eos_known = alone(no_end[9:], no_end[4:9], len(PLAIN))
    eos_known = alone(end[9:], end[4:9], len(PLAIN))
    no_eos_min_dict = alone(no_end[9:], no_end[4:5] + bytes(4), len(PLAIN))
    no_eos_nonaligned_dict = alone(no_end[9:], no_end[4:5] + struct.pack("<I", 6145), len(PLAIN))
    # 7-Zip and CPython write different SDK version bytes. Mutate only these
    # bytes to distinguish decoder property/layout compatibility from a whitelist.
    odd_version = b"\xfa\xfb" + python_segment[2:]
    return {
        "sample.bin": PLAIN,
        "7zip-eos.zip": native,
        "7zip-no-eos.zip": native_no_eos,
        "7zip-wide-properties.zip": native_wide,
        "python-eos.zip": as_python_zip,
        "python-forced-local-zip64.zip": python_zip(PLAIN, force_zip64=True),
        "python-empty.zip": python_zip(b""),
        "hand-empty-no-eos.zip": hand_zip(python_segment[:9] + empty_no_eos, data=b"", flags=0),
        "hand-full-zip64.zip": hand_zip(python_segment, zip64=True),
        "hand-descriptor.zip": hand_zip(python_segment, flags=2 | 8),
        "hand-unknown-version.zip": hand_zip(odd_version),
        "bad-flag-eos-present.zip": hand_zip(end, flags=0),
        "bad-flag-eos-absent.zip": hand_zip(no_end),
        "bad-extra-properties.zip": hand_zip(end[:2] + b"\x06\x00" + end[4:9] + b"\x00" + end[9:]),
        "bad-short-properties.zip": hand_zip(end[:2] + b"\x04\x00" + end[4:8] + end[9:]),
        "bad-outside-properties.zip": hand_zip(end[:2] + b"\xff\xff" + end[4:]),
        "bad-incomplete-envelope.zip": hand_zip(end[:3]),
        "bad-properties-byte.zip": hand_zip(end[:4] + b"\xe1" + end[5:]),
        "bad-range-initializer.zip": hand_zip(end[:9] + b"\x01" + end[10:]),
        "bad-range-code-initializer.zip": hand_zip(end[:10] + b"\xff" * 4 + end[14:]),
        "bad-eos-one-byte-short.zip": hand_zip(end[:-1]),
        "bad-no-eos-one-byte-short.zip": hand_zip(no_end[:-1], flags=0),
        "bad-no-eos-nonzero-final.zip": hand_zip(no_end[:-1] + bytes([no_end[-1] ^ 2]), flags=0),
        "bad-eos-trailing.zip": hand_zip(end + b"\x00"),
        "bad-no-eos-trailing.zip": hand_zip(no_end + b"\x00", flags=0),
        "bad-zip-size-small.zip": hand_zip(end, data=PLAIN[:-1]),
        "bad-zip-size-large.zip": hand_zip(end, decoded=len(PLAIN) + 1),
        "bad-zip-crc.zip": hand_zip(end, crc=zlib.crc32(PLAIN) ^ 1),
        "xz-unknown.lzma": from_xz,
        "python-unknown.lzma": from_python,
        "python-empty.lzma": empty,
        "hand-empty-known-eos.lzma": empty[:5] + bytes(8) + empty[13:],
        "hand-empty-known-no-eos.lzma": alone(empty_no_eos, empty[:5], 0),
        "hand-known-no-eos.lzma": no_eos_known,
        "hand-known-eos.lzma": eos_known,
        "hand-wide-properties.lzma": alone(wide[9:], wide[4:9], 0xffffffffffffffff),
        "hand-dict-zero.lzma": no_eos_min_dict,
        "hand-dict-noncanonical.lzma": no_eos_nonaligned_dict,
        "bad-alone-missing-eos.lzma": alone(no_end[9:], no_end[4:9], 0xffffffffffffffff),
        "bad-alone-short-header.lzma": from_xz[:12],
        "bad-alone-short-initializer.lzma": from_xz[:17],
        "bad-alone-properties-byte.lzma": b"\xe1" + from_xz[1:],
        "bad-alone-range-initializer.lzma": from_xz[:13] + b"\x01" + from_xz[14:],
        "bad-alone-range-code-initializer.lzma": from_xz[:14] + b"\xff" * 4 + from_xz[18:],
        "bad-alone-unknown-eos-truncated.lzma": from_xz[:-1],
        "bad-alone-known-no-eos-truncated.lzma": no_eos_known[:-1],
        "bad-alone-known-nonzero-final.lzma": no_eos_known[:-1] + bytes([no_eos_known[-1] ^ 2]),
        "bad-alone-known-eos-truncated.lzma": eos_known[:-1],
        "bad-alone-size-small.lzma": alone(end[9:], end[4:9], len(PLAIN) - 1),
        "bad-alone-size-large.lzma": alone(end[9:], end[4:9], len(PLAIN) + 1),
        "bad-alone-known-no-eos-trailing.lzma": no_eos_known + b"\x00",
        "bad-alone-unknown-trailing.lzma": from_xz + b"\x00",
        "bad-alone-concatenated.lzma": from_xz + from_python,
    }


def output_properties(data):
    return {"size": len(data), "sha256": digest(data), "matches_sample": data == PLAIN,
            "matches_empty": not data}


def external_output(result):
    stderr = result.stderr.decode("utf-8", errors="replace").strip()
    if stderr.startswith(result.args[0] + ":"):
        stderr = "xz" + stderr[len(result.args[0]):]
    return {"exit": result.returncode, **output_properties(result.stdout),
            "stderr": stderr}


def python_member(data):
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            return output_properties(archive.read(NAME))
    except (OSError, EOFError, NotImplementedError, ValueError, lzma.LZMAError, zipfile.BadZipFile) as error:
        return {"error": type(error).__name__, "message": str(error)}


def python_alone(data):
    try:
        decoder = lzma.LZMADecompressor(format=lzma.FORMAT_ALONE, memlimit=32 * 1024 * 1024)
        output = decoder.decompress(data, max_length=2 * len(PLAIN) + 1)
        return {"eof": decoder.eof, "unused_input": len(decoder.unused_data),
                **output_properties(output)}
    except (OSError, EOFError, ValueError, lzma.LZMAError) as error:
        return {"error": type(error).__name__, "message": str(error)}


def observe(folder, files, sevenzip, xz):
    output = {}
    for name, data in sorted(files.items()):
        (folder / name).write_bytes(data)
        if name.endswith(".zip"):
            tests = run([sevenzip, "t", "-bd", "-bb0", "--", name], folder)
            seven = run([sevenzip, "x", "-so", "-bd", "-bb0", "--", name, NAME], folder)
            item = {"wire": zip_record(data)[1], "7zip_test_exit": tests.returncode,
                    "7zip_test_stderr": tests.stderr.decode("utf-8", errors="replace").strip(),
                    "7zip": external_output(seven), "python_zipfile": python_member(data)}
        elif name.endswith(".lzma"):
            seven = run([sevenzip, "x", "-so", "-bd", "-bb0", "-tlzma", "--", name], folder)
            native = run([xz, "--format=lzma", "--decompress", "--stdout",
                          "--memlimit-decompress=32MiB", "--", name], folder)
            item = {"wire": {"header_hex": data[:13].hex(), "total_size": len(data),
                             "size_field": struct.unpack_from("<Q", data, 5)[0] if len(data) >= 13 else None},
                    "7zip": external_output(seven), "xz": external_output(native),
                    "python_lzma": python_alone(data)}
        else:
            continue
        output[name] = item
    suffixes = {}
    for name in ("packet.bin.lzma", "packet-case.LZMA", "packet.tlz", "packet-other.bin"):
        (folder / name).write_bytes(files["xz-unknown.lzma"])
        before = set(os.listdir(folder))
        result = run([xz, "--decompress", "--keep", "--", name], folder)
        after = set(os.listdir(folder))
        new = {leaf: output_properties((folder / leaf).read_bytes()) for leaf in sorted(after - before)}
        listing = run([sevenzip, "l", "-ba", "-tlzma", "--", name], folder)
        suffixes[name] = {"xz_exit": result.returncode,
                          "xz_stderr": external_output(result)["stderr"],
                          "xz_outputs": new, "7zip_list_exit": listing.returncode,
                          "7zip_list": listing.stdout.decode("utf-8", errors="replace").strip()}
    return {"cases": output, "path_suffixes": suffixes}


def verify_boundaries(observations):
    cases = observations["cases"]
    for name in ("7zip-eos.zip", "7zip-no-eos.zip", "7zip-wide-properties.zip",
                 "python-eos.zip", "python-forced-local-zip64.zip", "hand-full-zip64.zip",
                 "hand-descriptor.zip", "hand-unknown-version.zip"):
        assert cases[name]["7zip_test_exit"] == 0 and cases[name]["7zip"]["matches_sample"], name
    for name in ("xz-unknown.lzma", "python-unknown.lzma", "hand-known-no-eos.lzma",
                 "hand-known-eos.lzma"):
        for tool in ("7zip", "xz"):
            result = cases[name][tool]
            assert result["exit"] == 0 and result["matches_sample"], (name, tool, result)
    for name in ("python-empty.zip", "hand-empty-no-eos.zip", "python-empty.lzma",
                 "hand-empty-known-eos.lzma", "hand-empty-known-no-eos.lzma"):
        assert cases[name]["7zip"]["exit"] == 0 and cases[name]["7zip"]["matches_empty"], name
    for name in ("bad-no-eos-nonzero-final.zip", "bad-eos-one-byte-short.zip",
                 "bad-eos-trailing.zip", "bad-no-eos-trailing.zip"):
        assert cases[name]["7zip_test_exit"] != 0 and cases[name]["7zip"]["matches_sample"], name
    result = cases["bad-alone-known-nonzero-final.lzma"]
    assert result["7zip"]["matches_sample"] and result["7zip"]["exit"] != 0
    assert result["xz"]["matches_sample"] and result["xz"]["exit"] != 0
    assert result["python_lzma"]["matches_sample"] and not result["python_lzma"]["eof"]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--7zz", required=True, dest="sevenzip", help="absolute executable path")
    parser.add_argument("--xz", default="/usr/bin/xz", help="absolute executable path")
    arguments = parser.parse_args()
    if not __debug__:
        parser.error("run without optimized mode so evidence assertions are enabled")
    root_files = ROOT.parents[2] / "Sources" / "OfficeIMO.Archives.Tests" / "Fixtures" / "IndependentLzmaContainers"
    checksums = ROOT / "fixtures.sha256"
    oracle_path = ROOT / "oracle.json"
    with tempfile.TemporaryDirectory(prefix="officeimo-lzma-containers-") as directory:
        folder = Path(directory)
        seven_id = require(run([arguments.sevenzip, "i"], folder)).decode().splitlines()
        xz_id = require(run([arguments.xz, "--version"], folder)).decode().splitlines()
        versions = {"7zip": next(line for line in seven_id if line.startswith("7-Zip")),
                    "7zip_sha256": digest(Path(arguments.sevenzip).read_bytes()),
                    "xz": xz_id, "xz_sha256": digest(Path(arguments.xz).read_bytes()),
                    "python": sys.version.splitlines()[0],
                    "python_sha256": digest(Path(sys.executable).read_bytes())}
        fixtures = build(folder, arguments.sevenzip, arguments.xz)
        hash_text = "".join(f"{digest(blob)}  {name}\n" for name, blob in sorted(fixtures.items()))
        observations = {"versions": versions, **observe(folder, fixtures, arguments.sevenzip, arguments.xz)}
        verify_boundaries(observations)
        assert checksums.read_text(encoding="utf-8") == hash_text, "regenerated hashes differ"
        assert set(os.listdir(root_files)) == (set(fixtures) | {"Descriptors"}), "fixture inventory differs"
        for name, blob in fixtures.items():
            assert (root_files / name).read_bytes() == blob, f"fixture differs: {name}"
        expected = json.loads(oracle_path.read_text(encoding="utf-8"))
        assert expected["versions"] == versions, "oracle versions or executable hashes differ"
        for name, item in observations["cases"].items():
            assert expected["cases"].get(name) == item, f"oracle outcome differs: {name}"
        assert expected == observations, "remaining oracle observations differ"
        print(f"Verified {len(fixtures)} fixture hashes, {len(observations['cases'])} oracle cases, "
              f"and {len(observations['path_suffixes'])} path suffixes.")


if __name__ == "__main__":
    main()
