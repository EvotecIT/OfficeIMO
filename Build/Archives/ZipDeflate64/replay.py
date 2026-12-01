#!/usr/bin/env python3
"""Qualify ZIP envelopes around fixed Deflate64 witnesses without decoding their raw wire format."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import struct
import subprocess
import zlib

UNZIP = Path("/usr/bin/unzip")
ZIP64 = 0xffffffff
DD_SIGNATURE = 0x08074b50
ENV = dict(os.environ, TZ="UTC", LC_ALL="C.UTF-8")
COMMANDS = []


def crc(data):
    return zlib.crc32(data)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def write(path, data):
    path.write_bytes(data)
    return path


def run(argv, cwd):
    command = [str(x) for x in argv]
    result = subprocess.run(command, cwd=cwd, stdin=subprocess.DEVNULL, env=ENV,
                            capture_output=True, timeout=30)
    COMMANDS.append({"argv": command, "cwd": str(cwd), "exit": result.returncode,
                     "stdout_bytes": len(result.stdout), "stdout_sha256": sha(result.stdout),
                     "stderr": result.stderr.decode("utf-8", "replace")})
    return result


def zip64_extra(expanded, packed):
    return struct.pack("<HHQQ", 1, 16, expanded, packed)


def make_zip(packed, plain, *, name=b"payload.bin", method=9, flags=0, descriptor=False, signed=True,
             zip64_local=False, zip64_central=False, zip64_end=False, zip64_descriptor=False,
             central_crc=None, declared_expanded=None, declared_packed=None,
             local_overrides=None, descriptor_overrides=None, cut_descriptor=None,
             version=None):
    raw_size = len(plain) if declared_expanded is None else declared_expanded
    packed_size = len(packed) if declared_packed is None else declared_packed
    crc_field = crc(plain) if central_crc is None else central_crc
    flags |= 8 if descriptor else 0
    if version is None:
        version = 45 if zip64_local or zip64_central or zip64_end else (21 if method == 9 else 20)

    local = {"flags": flags, "method": method, "crc": 0 if descriptor else crc_field,
             "packed": 0 if descriptor else packed_size, "raw": 0 if descriptor else raw_size, "name": name}
    if zip64_local:
        local_extra = zip64_extra(local["raw"], local["packed"])
        local["raw"] = local["packed"] = ZIP64
    else:
        local_extra = b""
    local.update(local_overrides or {})
    local_header = struct.pack("<I5H3I2H", 0x04034b50, version, local["flags"], local["method"],
                               0, 0x5021, local["crc"], local["packed"], local["raw"],
                               len(local["name"]), len(local_extra))
    stream = local_header + local["name"] + local_extra + packed
    if descriptor:
        values = {"crc": crc_field, "packed": packed_size, "raw": raw_size}
        values.update(descriptor_overrides or {})
        body = struct.pack("<IQQ" if zip64_descriptor else "<III",
                           values["crc"], values["packed"], values["raw"])
        if signed:
            body = struct.pack("<I", DD_SIGNATURE) + body
        if cut_descriptor is not None:
            body = body[:cut_descriptor]
        stream += body
    central_start = len(stream)
    central_extra = zip64_extra(raw_size, packed_size) if zip64_central else b""
    central = struct.pack("<I6H3I5H2I", 0x02014b50, 0x033f, version, flags, method, 0, 0x5021,
                          crc_field, ZIP64 if zip64_central else packed_size,
                          ZIP64 if zip64_central else raw_size, len(name), len(central_extra),
                          0, 0, 0, 0, 0) + name + central_extra
    central_end = central_start + len(central)
    global_metadata = b""
    if zip64_end:
        global_metadata = struct.pack("<IQ2H2I4Q", 0x06064b50, 44, 45, 45, 0, 0, 1, 1,
                                      len(central), central_start)
        global_metadata += struct.pack("<IIQI", 0x07064b50, 0, central_end, 1)
    end = struct.pack("<I4H2IH", 0x06054b50, 0, 0, 0xffff if zip64_end else 1,
                      0xffff if zip64_end else 1, ZIP64 if zip64_end else len(central),
                      ZIP64 if zip64_end else central_start, 0)
    return stream + central + global_metadata + end


def read_layout(wire):
    end = len(wire) - 22
    marker, disk, central_disk, local_count, count, central_size, central_offset, comment = struct.unpack_from("<I4H2IH", wire, end)
    assert marker == 0x06054b50 and disk == central_disk == comment == 0
    assert count == local_count and count in (1, 0xffff)
    has_global_zip64 = central_offset == ZIP64
    if has_global_zip64:
        locator, locator_disk, end64, disk_count = struct.unpack_from("<IIQI", wire, end - 20)
        assert locator == 0x07064b50 and locator_disk == 0 and disk_count == 1
        central_size, central_offset = struct.unpack_from("<QQ", wire, end64 + 40)
    cd = struct.unpack_from("<I6H3I5H2I", wire, central_offset)
    lf = struct.unpack_from("<I5H3I2H", wire, 0)
    assert cd[0] == 0x02014b50 and lf[0] == 0x04034b50
    assert cd[-1] == 0
    local_name_start = 30
    local_extra_start = local_name_start + lf[-2]
    packed_at = local_extra_start + lf[-1]
    central_name_start = central_offset + 46
    central_extra_start = central_name_start + cd[10]
    central_extra = wire[central_extra_start:central_extra_start + cd[11]]
    local_extra = wire[local_extra_start:packed_at]
    packed, expanded = cd[8], cd[9]
    if packed == ZIP64 and expanded == ZIP64:
        tag, field_size, expanded, packed = struct.unpack_from("<HHQQ", central_extra)
        assert tag == 1 and field_size == 16
    packed_end = packed_at + packed
    return {"archive_bytes": len(wire), "archive_sha256": sha(wire), "central_at": central_offset,
            "central_bytes": central_size, "global_zip64": has_global_zip64,
            "local_at": 0, "local_version": lf[1], "central_version": cd[2],
            "local_flags": lf[2], "central_flags": cd[3], "local_method": lf[3], "central_method": cd[4],
            "local_crc": f"{lf[6]:08x}", "central_crc": f"{cd[7]:08x}",
            "local_compressed_32": lf[7], "local_uncompressed_32": lf[8],
            "central_compressed_32": cd[8], "central_uncompressed_32": cd[9],
            "local_name_hex": wire[local_name_start:local_extra_start].hex(),
            "central_name_hex": wire[central_name_start:central_extra_start].hex(),
            "local_extra": local_extra.hex(), "central_extra": central_extra.hex(),
            "declared_packed": packed, "declared_expanded": expanded, "packed_at": packed_at,
            "packed_end": packed_end, "packed_sha256": sha(wire[packed_at:packed_end]),
            "after_packed_before_central": wire[packed_end:central_offset].hex()}


def make_native(root, seven, filename, plain, level):
    filename = filename + ".zip"
    member = root / "payload.bin"
    member.write_bytes(plain)
    # The recorded ZIP central directory stores regular-file mode 0777.
    member.chmod(0o777)
    os.utime(member, (1577836800, 1577836800))
    result = run([seven, "a", "-tzip", "-mm=Deflate64", f"-mx={level}", "-mmt=1",
                  "-mtm=off", "-mta=off", "-mtc=off", filename, member.name], root)
    assert result.returncode == 0, (result.stdout, result.stderr)
    return root / filename


def with_crc_suffix(message, target):
    """Solve for four original payload bytes whose checksum equals the descriptor marker."""
    extended = message + bytes(4)
    start = crc(extended)
    basis = {}
    for bit in range(32):
        value = (1 << bit).to_bytes(4, "little")
        difference = crc(message + value) ^ start
        suffix = 1 << bit
        while difference:
            high = difference.bit_length() - 1
            if high not in basis:
                basis[high] = (difference, suffix)
                break
            existing, existing_suffix = basis[high]
            difference ^= existing
            suffix ^= existing_suffix
    difference = target ^ start
    suffix = 0
    while difference:
        pivot, value = basis[difference.bit_length() - 1]
        difference ^= pivot
        suffix ^= value
    expected = message + suffix.to_bytes(4, "little")
    assert crc(expected) == target
    return expected


def capture(result, expected=None, include_output=False):
    item = {"exit": result.returncode, "stdout_bytes": len(result.stdout), "stdout_sha256": sha(result.stdout),
            "stderr": result.stderr.decode("utf-8", "replace")}
    if expected is not None:
        item["matches"] = result.stdout == expected
    if include_output:
        item["output"] = result.stdout.decode("utf-8", "replace")
    return item


def observe(root, seven, path, expected, kind, layout, report):
    name = path.name
    actual_layout = read_layout(path.read_bytes())
    layout[name] = actual_layout
    test_7zip = capture(run([seven, "t", "-y", name], root), include_output=True)
    test_unzip = capture(run([UNZIP, "-t", name], root), include_output=True)
    bytes_7zip = capture(run([seven, "x", "-so", "-y", name], root), expected=expected)
    bytes_unzip = capture(run([UNZIP, "-p", name], root), expected=expected)
    report[name] = {"expected_profile": kind, "expected_decoded_crc": f"{crc(expected):08x}",
                    "expected_decoded_bytes": len(expected), "expected_decoded_sha256": sha(expected),
                    "7zip_test": test_7zip, "unzip_test": test_unzip,
                    "7zip_extract": bytes_7zip, "unzip_extract": bytes_unzip}
    if kind == "admit":
        for test, output in ((test_7zip, bytes_7zip), (test_unzip, bytes_unzip)):
            assert test["exit"] == output["exit"] == 0 and output["matches"], (name, test, output)


def main():
    if not __debug__:
        raise SystemExit("The fixture replay requires validation assertions to be enabled.")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out", type=Path)
    parser.add_argument("--prior", type=Path, required=True, help="Raw fixtures from the 7z Deflate replay")
    parser.add_argument("--seven", type=Path, required=True, help="Path to the reference 7-Zip executable")
    args = parser.parse_args()
    prior = args.prior.resolve()
    seven = args.seven.resolve()
    root = args.out.resolve()
    root.mkdir(mode=0o700)

    len3 = (prior / "deflate64-length-3.raw").read_bytes()
    small = b"Z" * 4
    long_len = (prior / "deflate64-length-65538.raw").read_bytes()
    ordinary = (prior / "fixed-a.raw").read_bytes()
    nonzero_pad = (prior / "fixed-nonzero-final-pad.raw").read_bytes()
    raw_empty = (prior / "fixed-empty.raw").read_bytes()
    raw_ext = (prior / "deflate64-dynamic-distance-65536.raw").read_bytes()
    history = (prior / "synthetic-seed.bin").read_bytes()
    far = (prior / "native-far-a.bin").read_bytes() + (prior / "native-far-b.bin").read_bytes()
    colliding = with_crc_suffix((b"Checksum marker research. Synthetic payload. " * 2048), DD_SIGNATURE)
    layout = {}
    reports = {}

    for name, payload in (("len3-proof", small), ("long-length-proof", b"Z" * 65539),
                          ("far-proof", far), ("distance-65536-proof", history + history[:3]),
                          ("descriptor-crc-marker-proof", colliding)):
        write(root / f"{name}.bin", payload)
    for name, packed in (("len3-method9", len3), ("length-65538-method9", long_len),
                         ("distance-65536-method9", raw_ext), ("fixed-nonzero-final-pad", nonzero_pad)):
        write(root / f"{name}.raw", packed)
    for level in (1, 3, 5, 7, 9):
        name = f"native-level-{level}"
        native = make_native(root, seven, name, far, level)
        observe(root, seven, native, far, "admit", layout, reports)
    native_info = layout["native-level-5.zip"]
    native_bytes = (root / "native-level-5.zip").read_bytes()
    native_raw = native_bytes[native_info["packed_at"]:native_info["packed_end"]]
    known_7z_raw = (prior / "native-far-deflate64.raw").read_bytes()
    write(root / "native-level-5.raw", native_raw)

    native_collision = make_native(root, seven, "native-crc-marker", colliding, 5)
    observe(root, seven, native_collision, colliding, "admit", layout, reports)
    special = layout[native_collision.name]
    data = native_collision.read_bytes()
    collision_raw = data[special["packed_at"]:special["packed_end"]]
    assert special["local_method"] == special["central_method"] == 9
    write(root / "native-crc-marker.raw", collision_raw)
    native_empty = make_native(root, seven, "native-empty-store", b"", 5)
    observe(root, seven, native_empty, b"", "admit", layout, reports)
    assert layout[native_empty.name]["central_method"] == layout[native_empty.name]["declared_packed"] == 0
    (root / "payload.bin").unlink()

    def emitted(label, packed, expected, kind="admit", **kwargs):
        case = write(root / f"{label}.zip", make_zip(packed, expected, **kwargs))
        observe(root, seven, case, expected, kind, layout, reports)

    for hints in (0x0000, 0x0002, 0x0004, 0x0006):
        emitted(f"method9-hints-{hints:x}", len3, small, flags=hints)
        emitted(f"method8-hints-{hints:x}", ordinary, b"A", method=8, flags=hints)

    emitted("utf8-name", len3, small, name="żółć.bin".encode("utf-8"), flags=0x0800)
    emitted("descriptor-utf8-hints", len3, small, name="żółć.bin".encode("utf-8"), flags=0x0806, descriptor=True)
    emitted("nonzero-final-padding", nonzero_pad, b"A")
    emitted("native-7z-packed-rewrapped", known_7z_raw, far)
    emitted("distance-65536", raw_ext, history + history[:3])
    emitted("length-65538", long_len, b"Z" * 65539)

    for signature in (True, False):
        name_suffix = "signed" if signature else "unsigned"
        emitted(f"descriptor-classic-{name_suffix}", len3, small, flags=6, descriptor=True, signed=signature)
        emitted(f"descriptor-zip64-members-{name_suffix}", len3, small, flags=6,
                descriptor=True, signed=signature, zip64_local=True, zip64_central=True, zip64_descriptor=True)
        emitted(f"descriptor-sig-crc-{name_suffix}", collision_raw, colliding, descriptor=True, signed=signature)
    emitted("descriptor-local-zip64-only", len3, small, descriptor=True, zip64_local=True, zip64_descriptor=True)
    emitted("descriptor-global-zip64", len3, small, descriptor=True, zip64_local=True,
            zip64_central=True, zip64_descriptor=True, zip64_end=True)
    for name, tail in (("trailing-zero", b"\0"), ("trailing-junk", b"suffix"), ("trailing-second-stream", len3)):
        for use_descriptor in (False, True):
            emitted(name + ("-descriptor" if use_descriptor else ""), len3 + tail, small,
                    "reject-packed-extent", descriptor=use_descriptor)
    emitted("truncated-last-packed-byte", len3[:-1], small, "reject-truncated", descriptor=True)
    emitted("bad-crc", len3, small, "reject-crc", central_crc=crc(small) ^ 1)
    emitted("bad-raw-short-matching-prefix-crc", len3, small, "reject-output-size",
            declared_expanded=1, central_crc=crc(small[:1]))
    emitted("bad-raw-size-large", len3, small, "reject-output-size", declared_expanded=len(small) + 1)
    emitted("bad-local-flags", len3, small, "reject-header-disagreement", flags=6, local_overrides={"flags": 2})
    emitted("bad-local-descriptor-flag", len3, small, "reject-header-disagreement", descriptor=True, local_overrides={"flags": 0})
    emitted("bad-local-method", len3, small, "reject-header-disagreement", local_overrides={"method": 8})
    emitted("bad-local-crc", len3, small, "reject-header-disagreement", local_overrides={"crc": crc(small) ^ 1})
    emitted("bad-local-packed-size", len3, small, "reject-header-disagreement", local_overrides={"packed": len(len3) - 1})
    emitted("bad-local-expanded-size", len3, small, "reject-header-disagreement", local_overrides={"raw": len(small) - 1})
    emitted("bad-local-name", len3, small, "reject-header-disagreement", local_overrides={"name": b"PAYLOAD.BIN"})
    for key, bad in (("crc", crc(small) ^ 1), ("packed", len(len3) + 1), ("raw", len(small) + 1)):
        emitted(f"bad-descriptor-{key}", len3, small, "reject-descriptor", descriptor=True,
                descriptor_overrides={key: bad})
    emitted("bad-descriptor-missing", len3, small, "reject-descriptor", descriptor=True, cut_descriptor=0)
    emitted("bad-descriptor-truncated", len3, small, "reject-descriptor", descriptor=True, cut_descriptor=11)
    emitted("bad-descriptor-zip64-narrow", len3, small, "reject-descriptor-width", descriptor=True,
            zip64_local=True, zip64_central=True)
    emitted("classic-fields-wide-descriptor", len3, small, "unqualified-descriptor-width", descriptor=True,
            zip64_descriptor=True)
    emitted("reserved-bit4", len3, small, "unsupported-flag-profile", flags=0x10)
    emitted("patched-data-bit5", len3, small, "unsupported-flag-profile", flags=0x20)
    emitted("reserved-bit15", len3, small, "unsupported-flag-profile", flags=0x8000)
    emitted("empty-encoded", raw_empty, b"")
    emitted("empty-encoded-descriptor", raw_empty, b"", descriptor=True)
    emitted("empty-no-packed-stream", b"", b"", "reject-no-stream")
    emitted("empty-with-literal-packed", ordinary, b"", "reject-output-size")

    rows = ["file\tprofile\t7zz_t\tunzip_t\t7zz_x_bytes_match\tunzip_x_bytes_match\tpacked\tdecoded\tcompressed_sha256"]
    for name, entry in reports.items():
        t7, tu = entry["7zip_test"], entry["unzip_test"]
        x7, xu = entry["7zip_extract"], entry["unzip_extract"]
        meta = layout[name]
        rows.append(f"{name}\t{entry['expected_profile']}\t{t7['exit']}\t{tu['exit']}\t"
                    f"{x7['exit']}:{x7['stdout_bytes']}:{int(x7['matches'])}\t"
                    f"{xu['exit']}:{xu['stdout_bytes']}:{int(xu['matches'])}\t"
                    f"{meta['declared_packed']}\t{meta['declared_expanded']}\t{meta['packed_sha256']}")
    native_report = {"7zz": str(seven), "unzip": str(UNZIP),
                     "7zz_sha256": sha(seven.read_bytes()), "unzip_sha256": sha(UNZIP.read_bytes()),
                     "legacy_raw_sha256": sha(known_7z_raw), "native_zip_raw_sha256": sha(native_raw),
                     "native_zip_raw_equals_prior_7z_raw": native_raw == known_7z_raw,
                     "native_crc_matches_source": native_info["central_crc"] == f"{crc(far):08x}"}
    for executable in (seven, UNZIP):
        command = [executable, "i"] if executable == seven else [executable, "-v"]
        key = executable.name + "_version"
        native_report[key] = run(command, root).stdout.decode("utf-8", "replace").splitlines()[:22]
    for name, document in (("layouts.json", layout), ("oracles.json", reports), ("commands.json", COMMANDS),
                           ("native-evidence.json", native_report)):
        write(root / name, (json.dumps(document, indent=2, ensure_ascii=False) + "\n").encode())
    write(root / "oracles.tsv", ("\n".join(rows) + "\n").encode())
    fixture_files = sorted(path for path in root.iterdir() if path.suffix in (".zip", ".bin", ".raw"))
    write(root / "SHA256SUMS", "".join(f"{sha(path.read_bytes())}  {path.name}\n" for path in fixture_files).encode())
    print(f"{len(reports)} ZIP cases and {len(COMMANDS)} subprocess observations")
    print(native_report["native_zip_raw_equals_prior_7z_raw"])


if __name__ == "__main__":
    main()
