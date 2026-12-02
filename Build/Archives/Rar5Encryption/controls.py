"""Native positive and negative controls for the clean-room RAR5 crypto brief."""
import hashlib
import hmac
import json
from pathlib import Path
import subprocess
import sys
import unicodedata
import zlib

from bake import DEFAULT_CASES, ENV, PASSWORD_ASCII, PASSWORD_UTF8, ROOT, run, sha, verify_tools
from observe import block_header, candidate_values, cipher, encryption_record, require, vint, xor_fold

SEVENZIP_PIN = "f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5"


def capture(result):
    return dict(exit=result.returncode, stdout=result.stdout.decode("utf-8", errors="replace"),
                stderr=result.stderr.decode("utf-8", errors="replace"))


def first_file(raw):
    base = 8
    while base < len(raw):
        kind, flags, fields, extra, end, packed = block_header(raw[base:])
        if kind == 2:
            start_extra = extra
            while start_extra < end:
                size, after_size = vint(raw[base:], start_extra)
                field, body = vint(raw[base:], after_size)
                if field == 1:
                    return base, fields, base + body, base + after_size + size, base + end, packed
                start_extra = after_size + size
            raise ValueError("first file has no encryption extras")
        base += end + packed
    raise ValueError("no file record")


def rewrite_header_crc(raw, start, end):
    raw[start:start + 4] = zlib.crc32(raw[start + 4:end]).to_bytes(4, "little")


def check_bytes(seed):
    first8 = xor_fold(seed, 8)
    return first8 + hashlib.sha256(first8).digest()[:4]


def kdf_variant(base, kdf_offset, check_offset, crc_offset, head_start, payload_start, packed, enc, known, exponent):
    keys = candidate_values(PASSWORD_UTF8.encode("utf-8"), enc["salt"], exponent)
    changed = bytearray(base)
    changed[kdf_offset] = exponent
    changed[check_offset:check_offset + 12] = check_bytes(keys[32])
    hash_key = keys[16]
    crc = zlib.crc32(known).to_bytes(4, "little")
    changed[crc_offset:crc_offset + 4] = xor_fold(hmac.digest(hash_key, crc, "sha256"), 4)
    changed[payload_start:payload_start + packed] = cipher(keys[0], enc["iv"], known.ljust(packed, b"\x00"), decrypt=False)
    rewrite_header_crc(changed, head_start, payload_start)
    return changed


def build_controls(root):
    base = (root / "data-utf8-password.rar").read_bytes()
    known = (root / "stored.bin").read_bytes()
    head_start, fields, enc_start, enc_end, payload_start, packed = first_file(base)
    enc = encryption_record(base[enc_start:enc_end], True)
    require(enc["flags"] == 3 and packed == 48, "base fixture profile drift")
    _, kdf_offset = vint(base, vint(base, enc_start)[1])
    check_offset = enc_end - 12
    file_flags, field = vint(base, head_start + fields)
    _, field = vint(base, field)  # Known unpacked size.
    _, field = vint(base, field)  # Host attributes.
    require(file_flags & 4, "base fixture has no CRC")
    crc_offset = field + (4 if file_flags & 2 else 0)

    bad_digest = bytearray(base)
    bad_digest[check_offset + 8] ^= 0x80
    rewrite_header_crc(bad_digest, head_start, payload_start)

    bad_check = bytearray(base)
    bad_check[check_offset] ^= 0x80
    check8 = bad_check[check_offset:check_offset + 8]
    bad_check[check_offset + 8:check_offset + 12] = hashlib.sha256(check8).digest()[:4]
    rewrite_header_crc(bad_check, head_start, payload_start)

    too_large_count = bytearray(base)
    too_large_count[kdf_offset] = 255
    rewrite_header_crc(too_large_count, head_start, payload_start)

    bad_data = bytearray(base)
    bad_data[payload_start] ^= 0x01

    archive_header = bytearray((root / "headers-crc-store.rar").read_bytes())
    _, _, _, _, end, _ = block_header(archive_header[8:])
    archive_header[8 + end] ^= 1  # Physical IV before encrypted main header.

    keys = candidate_values(PASSWORD_UTF8.encode("utf-8"), enc["salt"], enc["count"])
    replace_padding = bytearray(base)
    replace_padding[payload_start:payload_start + packed] = cipher(keys[0], enc["iv"],
        known.ljust(packed, b"\xA5"), decrypt=False)

    # Reuse the same proved fixed-size stored member but tell the header to span one extra AES block.
    extra_padding = bytearray(base)
    raw_header = extra_padding[head_start:payload_start]
    _, field = vint(raw_header, 4)
    _, field = vint(raw_header, field)
    _, field = vint(raw_header, field)
    _, field = vint(raw_header, field)
    size, next_field = vint(raw_header, field)
    width = next_field - field
    require(size == packed and packed + 16 < (1 << (7 * width)), "unexpected size field width")
    extended = packed + 16
    encoded = bytes(((extended >> (7 * index)) & 127) | (128 if index < width - 1 else 0)
                    for index in range(width))
    extra_padding[head_start + field:head_start + next_field] = encoded
    extra_padding[payload_start:payload_start + packed] = cipher(keys[0], enc["iv"],
        known.ljust(packed + 16, b"\xA5"), decrypt=False)
    rewrite_header_crc(extra_padding, head_start, payload_start)

    return {
        "data-bad-check-digest": (bad_digest, PASSWORD_UTF8),
        "data-altered-check-valid-digest": (bad_check, PASSWORD_UTF8),
        "data-exponent-255": (too_large_count, PASSWORD_UTF8),
        "data-damaged-ciphertext": (bad_data, PASSWORD_UTF8),
        "data-truncated-ciphertext": (base[:payload_start + packed - 1], PASSWORD_UTF8),
        "header-damaged-iv": (archive_header, PASSWORD_ASCII),
        "data-nonzero-padding": (replace_padding, PASSWORD_UTF8),
        "data-extra-padding-block": (extra_padding, PASSWORD_UTF8),
        **{f"data-exponent-{count}": (kdf_variant(base, kdf_offset, check_offset, crc_offset,
            head_start, payload_start, packed, enc, known, count), PASSWORD_UTF8)
            for count in (0, 7, 16)},
    }


def run_unrar_trials(root):
    controls = build_controls(root)
    readings = {}
    files = {}
    for case, (raw, password) in controls.items():
        name = "control-" + case + ".rar"
        (root / name).write_bytes(raw)
        files[name] = sha(raw)
        result = run("unrar", ["t", "-cfg-", "-ierr", "-p" + password, name], root, ok=False)
        readings[case] = capture(result)
        if result.returncode == 0:
            exposed = run("unrar", ["p", "-cfg-", "-inul", "-p" + password, name, "stored.bin"], root).stdout
            require(exposed == (root / "stored.bin").read_bytes(), "altered fixture exposes noncanonical bytes")
            readings[case]["exactMemberSha256"] = sha(exposed)
    for case, command, credential, name, member in (
        ("data-list-missing", "lt", None, "data-crc-store", None),
        ("header-list-missing", "lt", None, "headers-crc-store", None),
        ("data-test-missing", "t", None, "data-crc-store", None),
        ("data-empty-missing", "t", None, "data-crc-store", "empty.bin"),
        ("header-test-missing", "t", None, "headers-crc-store", None),
        ("data-test-wrong", "t", "wrong", "data-crc-store", None),
        ("header-test-wrong", "t", "wrong", "headers-crc-store", None),
        ("utf8-normalization-differs", "t", unicodedata.normalize("NFD", PASSWORD_UTF8), "headers-utf8-password", None),
    ):
        result = run("unrar", [command, "-cfg-", "-ierr", "-p-" if credential is None else "-p" + credential, name + ".rar",
                       *([member] if member else [])], root, ok=False)
        readings[case] = capture(result)
        mangled = readings[case]["stdout"] + readings[case]["stderr"]
        readings[case]["visibleFilename"] = "stored.bin" in mangled
    return readings, files


def run_sevenzip_trials(root, sevenzip):
    if sha(sevenzip.read_bytes()) != SEVENZIP_PIN:
        raise ValueError("7zz binary SHA-256 mismatch")
    readings = {}
    for case, protection, _, _, password, names in DEFAULT_CASES:
        if protection == "clear":
            continue
        fixture = case + ".rar"
        for name in names:
            result = subprocess.run(
                [str(sevenzip), "x", "-so", "-bso0", "-bsp0", "-p" + password, fixture, name],
                cwd=root,
                env=ENV,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                check=False,
                timeout=5,
            )
            exact = result.stdout == (root / name).read_bytes()
            readings[case + "/" + name] = {"exit": result.returncode,
                "exact": exact, "stdoutSha256": sha(result.stdout),
                "stderr": result.stderr.decode("utf-8", errors="replace")}
            require(result.returncode == 0 and exact, f"7zz rejected or differed for {fixture}/{name}")
    return readings


def main(root, sevenzip):
    verify_tools()
    native, files = run_unrar_trials(root)
    secondary = run_sevenzip_trials(root, sevenzip)
    report = {"unrar": native, "7zz": secondary, "controls": files}
    (root / "controls.json").write_text(json.dumps(report, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    print(f"Recorded {len(native)} primary native controls and {len(secondary)} independent 7zz member matches")
    for case, result in native.items():
        final_line = (result["stderr"] or result["stdout"]).strip().splitlines()[-1:]
        print(case, result["exit"], "visible" if result.get("visibleFilename") else "", final_line)


if __name__ == "__main__":
    require(sys.flags.optimize == 0 and len(sys.argv) == 3, "run without Python optimization and supply corpus directory and 7zz binary")
    main(Path(sys.argv[1]).absolute(), Path(sys.argv[2]).absolute())
