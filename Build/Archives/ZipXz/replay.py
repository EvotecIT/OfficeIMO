#!/usr/bin/env python3
"""Replay published ZIP/XZ format controls and independently check exact member bytes."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import struct
import subprocess
import zipfile
import zlib

MAGIC = bytes.fromhex("fd377a585a00")
METHOD_XZ = 95
MARKER = 0xFFFFFFFF
ZIP64_EXTRA = 0x0001
BIT_DESCRIPTOR = 0x0008
BIT_UTF8 = 0x0800
DOS_DAY = 10273  # 2000-01-01
STAMP = 946684800
MEMBER = "member.bin"
PRINTED = b"Ordinary ZIP member, independently compressed with XZ.\n"
BODY = PRINTED * 150 + bytes(range(256)) * 4
BODY_ALT = b"Second member sentinel\0\xff" * 75
TOOL_SHA = {
    "seven": "f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5",
    "bsd": "a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e",
    "xz": "9e38d1c49a0817d6c73e49b912a99baf88b8880da472289b43d3e2adfb2b522e",
    "linux_bsd": "28f67b5fe23d5592ae3460dabc2ff4960f83ca527f47896d2736ec23e7a05e96",
    "linux_archive": "2d8605282b26359a0994017373bff09fc7c9a6ed9ab7e1a4fd980b8ffcf1cd40",
    "linux_lzma": "26b37d25f7ca2a2d348de8ecabacda12e921cd933b21fa069a179760db77219d",
}
ENV = dict(os.environ, LC_ALL="C.UTF-8", TZ="UTC")
for variable in ("XZ_DEFAULTS", "XZ_OPT", "TAR_OPTIONS", "ZIPOPT", "UNZIPOPT",
                 "LD_LIBRARY_PATH", "LD_PRELOAD", "LD_AUDIT"):
    ENV.pop(variable, None)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def run(argv, folder, *, input=None, check=True):
    result = subprocess.run(argv, cwd=folder, env=ENV, input=input,
                            capture_output=True, timeout=45, check=check)
    if result.returncode < 0:
        raise RuntimeError(f"{Path(argv[0]).name} terminated by signal {-result.returncode}")
    return result


def xz_compress(xz, folder, content, *args):
    return run([xz, "--threads=1", "-0", "-c", *args], folder, input=content).stdout


def write_input(path, data):
    path.write_bytes(data)
    path.chmod(0o644)
    os.utime(path, (STAMP, STAMP))


def extra64(*values):
    return struct.pack("<HH" + "Q" * len(values), ZIP64_EXTRA, 8 * len(values), *values)


def envelope(name, packed, plain, *, zip64=False, archive_zip64=False, descriptor=None,
             version=None, local_method=METHOD_XZ, method=METHOD_XZ, local64_exact=False,
             crc_xor=0, descriptor_crc_xor=0, descriptor_packed_delta=0,
             descriptor_plain_delta=0, plain_delta=0, extra_flags=0):
    """Build only ZIP records around bytes already produced by native XZ Utils."""
    version = version or (45 if zip64 else 20)
    flags = BIT_DESCRIPTOR if descriptor else 0
    flags |= extra_flags
    if not name.isascii():
        flags |= BIT_UTF8
    encoded_name = name.encode("utf-8")
    compressed, expanded = len(packed), len(plain) + plain_delta
    crc = zlib.crc32(plain) ^ crc_xor
    has_descriptor = descriptor is not None
    local_crc = 0 if has_descriptor else crc
    if zip64:
        local_packed = local_plain = MARKER
        local_extra = extra64(0, 0) if has_descriptor and not local64_exact else extra64(expanded, compressed)
    else:
        local_packed, local_plain = (0, 0) if has_descriptor else (compressed, expanded)
        local_extra = b""
    local = struct.pack("<I5H3I2H", 0x04034B50, version, flags, local_method, 0, DOS_DAY,
                        local_crc, local_packed, local_plain, len(encoded_name), len(local_extra))
    local += encoded_name + local_extra
    data_end = len(local) + compressed
    tail = b""
    if has_descriptor:
        size_type = "Q" if zip64 else "I"
        tail = struct.pack("<I" + 2 * size_type, crc ^ descriptor_crc_xor,
                           compressed + descriptor_packed_delta, expanded + descriptor_plain_delta)
        if descriptor == "signed":
            tail = struct.pack("<I", 0x08074B50) + tail
    central_offset = data_end + len(tail)
    central_extra = extra64(expanded, compressed, 0) if zip64 else b""
    central_size_field = MARKER if zip64 else compressed
    central_plain_field = MARKER if zip64 else expanded
    central_position_field = MARKER if zip64 else 0
    central = struct.pack("<I6H3I5H2I", 0x02014B50, 0x033F, version, flags, method,
                          0, DOS_DAY, crc, central_size_field, central_plain_field,
                          len(encoded_name), len(central_extra), 0, 0, 0, 0, central_position_field)
    central += encoded_name + central_extra
    if archive_zip64:
        end_offset = central_offset + len(central)
        zip64_end = struct.pack("<IQ2H2I4Q", 0x06064B50, 44, 0x033F, 45, 0, 0, 1, 1,
                                 len(central), central_offset)
        zip64_end += struct.pack("<IIQI", 0x07064B50, 0, end_offset, 1)
        end = struct.pack("<I4H2IH", 0x06054B50, 0, 0, 0xFFFF, 0xFFFF, MARKER, MARKER, 0)
    else:
        zip64_end = b""
        end = struct.pack("<I4H2IH", 0x06054B50, 0, 0, 1, 1, len(central), central_offset, 0)
    return local + packed + tail + central + zip64_end + end


def metadata(path):
    archive = path.read_bytes()
    with zipfile.ZipFile(path) as parsed:
        starts = sorted([entry.header_offset for entry in parsed.infolist()] + [parsed.start_dir])
        result = {}
        for entry in parsed.infolist():
            fields = struct.unpack_from("<I5H3I2H", archive, entry.header_offset)
            sig, needed, flags, method, _, _, crc, packed, expanded, name_size, extra_size = fields
            assert sig == 0x04034B50
            payload_at = entry.header_offset + 30 + name_size + extra_size
            payload_end = payload_at + entry.compress_size
            next_record = starts[starts.index(entry.header_offset) + 1]
            assert payload_end <= next_record
            payload = archive[payload_at:payload_end]
            extra = archive[payload_at - extra_size:payload_at]
            tail = archive[payload_end:next_record]
            result[entry.filename] = {
                "central": {
                    "method": entry.compress_type, "flags": entry.flag_bits,
                    "version_needed": entry.extract_version, "version_made_by": entry.create_version,
                    "crc32": f"{entry.CRC:08x}", "packed": entry.compress_size, "expanded": entry.file_size,
                    "extra_hex": entry.extra.hex(),
                },
                "local": {
                    "method": method, "flags": flags, "version_needed": needed, "crc32": f"{crc:08x}",
                    "packed": packed, "expanded": expanded, "extra_hex": extra.hex(),
                },
                "payload_offset": payload_at,
                "payload_sha256": sha(payload),
                "payload_first_12": payload[:12].hex(),
                "xz_check": payload[7] & 15 if payload.startswith(MAGIC) else None,
                "descriptor_hex": tail.hex(),
            }
        return result


def summarize(run_result, expected):
    return {
        "exit": run_result.returncode, "size": len(run_result.stdout), "sha256": sha(run_result.stdout),
        "exact": run_result.returncode == 0 and run_result.stdout == expected,
    }


def exercise(case, folder, tools, expected):
    archive = folder / case
    records = metadata(archive)
    results = {
        "sha256": sha(archive.read_bytes()),
        "entries": records,
        "test_7z_exit": run([tools["seven"], "t", "-bd", "-bb0", archive.name],
                            folder, check=False).returncode,
        "results": {},
    }
    for name, plain in expected.items():
        fields = records[name]
        data = archive.read_bytes()
        first = fields["payload_offset"]
        payload = data[first:first + fields["central"]["packed"]]
        seven = run([tools["seven"], "x", "-so", "-bd", "-bb0", archive.name, name],
                    folder, check=False)
        # Native bsdtar codepage handling on Windows can make a non-ASCII selection fail.
        bsd_args = [tools["bsd"], "-xOf", archive.name]
        if len(records) > 1:
            bsd_args.append(name)
        bsd = run(bsd_args, folder, check=False)
        linux_bsd = run([tools["linux_bsd"], "-xOf", archive.name, name], folder, check=False)
        linux_pipe = run([tools["linux_bsd"], "-xOf", "-", name], folder, input=data, check=False)
        xz = None
        if fields["central"]["method"] == METHOD_XZ:
            xz = run([tools["xz"], "-dc", "--format=xz"], folder, input=payload, check=False)
            packet = folder / ".member-proof.xz"
            packet.write_bytes(payload)
            try:
                listing = run([tools["xz"], "--robot", "--list", packet.name], folder, check=False)
            finally:
                packet.unlink()
            if listing.returncode == 0:
                row = next(line for line in listing.stdout.decode("ascii").splitlines() if line.startswith("file\t"))
                _, streams, blocks, compressed, expanded, _, check, padding = row.split("\t")
                fields["xz_index"] = {
                    "streams": int(streams), "blocks": int(blocks), "packed": int(compressed),
                    "expanded": int(expanded), "check": check, "padding": int(padding),
                }
        results["results"][name] = {
            "expected_size": len(plain), "expected_sha256": sha(plain),
            "seven_zip": summarize(seven, plain), "windows_bsdtar": summarize(bsd, plain),
            "linux_bsdtar": summarize(linux_bsd, plain),
            "linux_bsdtar_pipe": summarize(linux_pipe, plain),
            "xz_payload": summarize(xz, plain) if xz else None,
        }
    return results


def generate(folder, tools):
    write_input(folder / MEMBER, BODY)
    write_input(folder / "following.bin", BODY_ALT)
    write_input(folder / "żółć.txt", BODY_ALT)
    write_input(folder / "empty.bin", b"")
    seven = tools["seven"]
    native = [seven, "a", "-tzip", "-mx=5", "-mmt=1", "-mtm=off", "-mta=off", "-mtc=off"]
    run([*native, "-mm=XZ", "native-seek.zip", MEMBER, "following.bin"], folder)
    streamed = run([*native, "-mm=95", "-mcu=on", "-so", "unused.zip", "żółć.txt"], folder).stdout
    (folder / "native-stream-utf8.zip").write_bytes(streamed)
    run([*native, "-mm=XZ", "native-empty-store.zip", "empty.bin"], folder)
    run([*native, "-mm=LZMA", "native-method14-control.zip", MEMBER], folder)
    expected = {
        "native-seek.zip": {MEMBER: BODY, "following.bin": BODY_ALT},
        "native-stream-utf8.zip": {"żółć.txt": BODY_ALT},
        "native-empty-store.zip": {"empty.bin": b""},
        "native-method14-control.zip": {MEMBER: BODY},
    }
    xz = tools["xz"]
    classic = xz_compress(xz, folder, BODY, "--check=crc32")
    crc64 = xz_compress(xz, folder, BODY, "--check=crc64")
    none = xz_compress(xz, folder, BODY, "--check=none")
    sha256 = xz_compress(xz, folder, BODY, "--check=sha256")
    delta = xz_compress(xz, folder, BODY, "--check=crc32", "--delta=dist=4", "--lzma2=dict=64KiB")
    x86 = xz_compress(xz, folder, BODY, "--check=crc32", "--x86", "--lzma2=dict=64KiB")
    multiblock = xz_compress(xz, folder, BODY, "--check=crc32", "--block-size=4096")
    first = xz_compress(xz, folder, BODY[:4000], "--check=crc32")
    second = xz_compress(xz, folder, BODY[4000:], "--check=crc32")
    bad_header_crc = classic[:8] + bytes([classic[8] ^ 1]) + classic[9:]
    bad_footer_crc = classic[:-12] + bytes([classic[-12] ^ 1]) + classic[-11:]
    index_size = (struct.unpack_from("<I", classic, len(classic) - 8)[0] + 1) * 4
    check_start = len(classic) - 12 - index_size - 4
    assert check_start > 12
    bad_block_crc = classic[:check_start] + bytes([classic[check_start] ^ 1]) + classic[check_start + 1:]
    check_none_empty = xz_compress(xz, folder, b"", "--check=none")
    authored_cases = {
        "authored-seek-crc32.zip": (classic, BODY, {}),
        "authored-seek-crc64.zip": (crc64, BODY, {}),
        "authored-seek-check-none.zip": (none, BODY, {}),
        "authored-seek-sha256.zip": (sha256, BODY, {}),
        "authored-seek-delta.zip": (delta, BODY, {}),
        "authored-seek-x86.zip": (x86, BODY, {}),
        "authored-multiblock.zip": (multiblock, BODY, {}),
        "authored-classic-unsigned.zip": (classic, BODY, {"descriptor": "unsigned"}),
        "authored-classic-signed.zip": (classic, BODY, {"descriptor": "signed"}),
        "authored-member-zip64.zip": (classic, BODY, {"zip64": True}),
        "authored-archive-zip64.zip": (classic, BODY, {"zip64": True, "archive_zip64": True}),
        "authored-zip64-signed.zip": (classic, BODY, {"zip64": True, "archive_zip64": True, "descriptor": "signed"}),
        "authored-zip64-unsigned.zip": (classic, BODY, {"zip64": True, "archive_zip64": True, "descriptor": "unsigned"}),
        "authored-zip64-local-sized.zip": (classic, BODY, {"zip64": True, "descriptor": "signed", "local64_exact": True}),
        "control-empty-xz-stream.zip": (check_none_empty, b"", {}),
        "control-non-20-version.zip": (classic, BODY, {"version": 63}),
        "control-lzma-flag-bit1.zip": (classic, BODY, {"extra_flags": 2}),
        "control-concatenated-streams.zip": (first + second, BODY, {}),
        "control-inter-stream-padding.zip": (first + bytes(4) + second, BODY, {}),
        "control-trailing-stream-padding.zip": (classic + bytes(4), BODY, {}),
        "control-trailing-one-byte.zip": (classic + b"\0", BODY, {}),
        "control-trailing-nonzero.zip": (classic + b"junk", BODY, {}),
        "control-bad-outer-crc.zip": (classic, BODY, {"crc_xor": 1}),
        "control-bad-outer-size.zip": (classic, BODY, {"plain_delta": 1}),
        "control-bad-xz-header-crc.zip": (bad_header_crc, BODY, {}),
        "control-bad-xz-footer-crc.zip": (bad_footer_crc, BODY, {}),
        "control-bad-xz-block-crc.zip": (bad_block_crc, BODY, {}),
        "control-truncated-xz.zip": (classic[:-4], BODY, {}),
        "control-local-method14.zip": (classic, BODY, {"local_method": 14}),
        "control-bad-descriptor-crc.zip": (classic, BODY, {"descriptor": "signed", "descriptor_crc_xor": 1}),
        "control-bad-descriptor-packed.zip": (classic, BODY, {"descriptor": "signed", "descriptor_packed_delta": 1}),
        "control-bad-descriptor-expanded.zip": (classic, BODY, {"descriptor": "signed", "descriptor_plain_delta": 1}),
    }
    for label, (payload, plain, options) in authored_cases.items():
        (folder / label).write_bytes(envelope(MEMBER, payload, plain, **options))
        expected[label] = {MEMBER: plain}
    powerpc = xz_compress(xz, folder, BODY, "--check=crc32", "--powerpc", "--lzma2=dict=64KiB")
    powerpc_archive = "control-powerpc-profile.zip"
    (folder / powerpc_archive).write_bytes(envelope(MEMBER, powerpc, BODY))
    with zipfile.ZipFile(folder / powerpc_archive, "a") as package:
        package.writestr(zipfile.ZipInfo("following.bin", (2000, 1, 1, 0, 0, 0)), BODY_ALT)
    expected[powerpc_archive] = {MEMBER: BODY, "following.bin": BODY_ALT}
    return expected


def verify_linux_dependencies(tools):
    expected = {
        "xz": {"liblzma.so.5": "linux_lzma"},
        "linux_bsd": {"libarchive.so.13": "linux_archive", "liblzma.so.5": "linux_lzma"},
    }
    for program, dependencies in expected.items():
        listing = run(["/usr/bin/ldd", tools[program]], Path.cwd()).stdout.decode("utf-8")
        resolved = {}
        for line in listing.splitlines():
            soname, separator, target = line.partition("=>")
            if separator:
                resolved[soname.strip()] = Path(target.split(" (", 1)[0].strip())
        for soname, pin in dependencies.items():
            library = resolved.get(soname)
            if library is None or not library.is_file() or sha(library.read_bytes()) != TOOL_SHA[pin]:
                raise RuntimeError(f"{program} resolves an unqualified {soname}: {library}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--seven", type=Path, required=True)
    parser.add_argument("--bsd", type=Path, required=True)
    parser.add_argument("--xz", type=Path, default=Path("/usr/bin/xz"))
    parser.add_argument("--linux-bsd", type=Path, required=True)
    parser.add_argument("--linux-archive", type=Path, default=Path("/usr/lib/x86_64-linux-gnu/libarchive.so.13"))
    parser.add_argument("--linux-lzma", type=Path, default=Path("/usr/lib/x86_64-linux-gnu/liblzma.so.5"))
    args = parser.parse_args()
    tools = {name: getattr(args, name).absolute() for name in TOOL_SHA}
    for name, path in tools.items():
        digest = sha(path.read_bytes())
        if digest != TOOL_SHA[name]:
            raise RuntimeError(f"Unexpected {name} executable SHA-256: {digest}")
    verify_linux_dependencies(tools)
    folder = args.out.resolve()
    folder.mkdir()
    expected = generate(folder, tools)
    observations = {name: exercise(name, folder, tools, expected[name]) for name in sorted(expected)}
    for name in ("native-seek.zip", "native-stream-utf8.zip"):
        for member in observations[name]["entries"].values():
            assert member["central"]["method"] == member["local"]["method"] == METHOD_XZ
            assert member["central"]["version_needed"] == member["local"]["version_needed"] == 20
            assert member["payload_first_12"].startswith(MAGIC.hex())
            assert member["xz_check"] == 1
            assert member["xz_index"]["streams"] == 1 and member["xz_index"]["padding"] == 0
            assert member["xz_index"]["packed"] == member["central"]["packed"]
            assert member["xz_index"]["expanded"] == member["central"]["expanded"]
        for result in observations[name]["results"].values():
            assert result["seven_zip"]["exact"] and result["windows_bsdtar"]["exact"] and result["xz_payload"]["exact"]
    assert observations["native-stream-utf8.zip"]["entries"]["żółć.txt"]["central"]["flags"] == 0x808
    stream_entry = observations["native-stream-utf8.zip"]["entries"]["żółć.txt"]
    central = stream_entry["central"]
    assert stream_entry["local"]["crc32"] == "00000000"
    assert stream_entry["local"]["packed"] == stream_entry["local"]["expanded"] == 0
    assert bytes.fromhex(stream_entry["descriptor_hex"]) == struct.pack(
        "<4I", 0x08074B50, int(central["crc32"], 16), central["packed"], central["expanded"])
    assert observations["native-empty-store.zip"]["entries"]["empty.bin"]["central"]["method"] == 0
    assert observations["native-method14-control.zip"]["entries"][MEMBER]["central"]["method"] == 14
    assert observations["authored-multiblock.zip"]["entries"][MEMBER]["xz_index"]["blocks"] == 3
    for name in sorted(name for name in observations if name.startswith("authored-")):
        entry = observations[name]["entries"][MEMBER]
        assert entry["xz_index"]["streams"] == 1 and entry["xz_index"]["padding"] == 0, name
        result = observations[name]["results"][MEMBER]
        assert all(result[reader]["exact"] for reader in ("seven_zip", "windows_bsdtar", "linux_bsdtar", "xz_payload")), name
    for name in ("control-concatenated-streams.zip", "control-inter-stream-padding.zip", "control-trailing-stream-padding.zip"):
        result = observations[name]["results"][MEMBER]
        assert result["seven_zip"]["exact"] and result["windows_bsdtar"]["exit"] != 0, name
    for name in ("control-bad-outer-crc.zip", "control-bad-outer-size.zip", "control-local-method14.zip",
                 "control-bad-xz-header-crc.zip", "control-bad-xz-footer-crc.zip",
                 "control-bad-xz-block-crc.zip", "control-truncated-xz.zip",
                 "control-trailing-one-byte.zip", "control-trailing-nonzero.zip"):
        result = observations[name]["results"][MEMBER]
        assert result["seven_zip"]["exit"] != 0 and result["windows_bsdtar"]["exit"] != 0, name
    for name in ("control-bad-descriptor-crc.zip", "control-bad-descriptor-packed.zip", "control-bad-descriptor-expanded.zip"):
        result = observations[name]["results"][MEMBER]
        assert result["seven_zip"]["exact"] and result["windows_bsdtar"]["exact"], name
    mixed = observations["control-powerpc-profile.zip"]["results"]
    assert mixed[MEMBER]["xz_payload"]["exact"]
    assert all(result[reader]["exact"] for result in mixed.values()
               for reader in ("seven_zip", "windows_bsdtar", "linux_bsdtar"))
    assert observations["authored-zip64-local-sized.zip"]["results"][MEMBER]["linux_bsdtar_pipe"]["exact"]
    assert observations["authored-classic-signed.zip"]["results"][MEMBER]["linux_bsdtar_pipe"]["exit"] != 0
    assert observations["authored-zip64-signed.zip"]["results"][MEMBER]["linux_bsdtar_pipe"]["exit"] != 0
    (folder / "observations.json").write_text(json.dumps(observations, ensure_ascii=False, indent=2) + "\n",
                                               encoding="utf-8")
    fixtures = sorted([*folder.glob("*.zip"), *folder.glob("*.bin"), *folder.glob("*.txt")])
    (folder / "SHA256SUMS").write_text("".join(f"{sha(path.read_bytes())}  {path.name}\n" for path in fixtures),
                                      encoding="utf-8")
    print(f"{len(observations)} archive cases and {len(fixtures)} fixture hashes")


if __name__ == "__main__":
    if not __debug__:
        raise SystemExit("The fixture replay requires validation assertions enabled.")
    main()
