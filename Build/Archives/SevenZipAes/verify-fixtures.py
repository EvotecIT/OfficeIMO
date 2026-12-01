"""Produce and replay bounded 7zz and standards-based AES fixture observations."""
from argparse import ArgumentParser
import json
from hashlib import sha256
from pathlib import Path
import subprocess
import sys
import unicodedata
from unittest.mock import patch

from format_probe import (AES, aes_encrypt, aes_properties, cbc, create_archive, crc, encode_stream,
                          inspect, key_for, plain_header, read_next)

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "fixtures"
ASCII = "Orbit!Fixture"
UNICODE = "Za\u017c\u00f3\u0142\u0107-e\u0301-\U0001f52d"
OTHER = "Independent-data-key"
WRONG = "KnownWrong"
CORE = {
    "plain.bin": b"Orbit calibration signal!\n" + bytes(range(13)),
    "empty.bin": b"",
    "repeat.bin": b"Orbit calibration signal!\n" * 100,
    "aligned.bin": bytes(range(32)),
}
NORMAL = {
    "data-copy": ("Copy", False, False, ASCII, ["plain.bin", "empty.bin"]),
    "header-copy": ("Copy", True, False, ASCII, ["plain.bin", "empty.bin"]),
    "header-compressed": ("LZMA2", True, True, ASCII, ["plain.bin", "repeat.bin", "empty.bin"]),
    "empty-data": ("Copy", False, False, ASCII, ["empty.bin"]),
    "empty-header": ("Copy", True, False, ASCII, ["empty.bin"]),
    "unicode-header": ("Copy", True, False, UNICODE, ["plain.bin"]),
    "data-aligned": ("Copy", False, False, ASCII, ["aligned.bin"]),
    "data-lzma": ("LZMA", False, False, ASCII, ["plain.bin", "repeat.bin"]),
    "data-bzip2": ("BZip2", False, False, ASCII, ["plain.bin", "repeat.bin"]),
}
CALLS = []


def oracle(exe, args, stdin=b""):
    result = subprocess.run(exe + args, cwd=DATA, capture_output=True, input=stdin, timeout=30, check=False)
    CALLS.append({
        "args": args,
        "exit": result.returncode,
        "stdout_bytes": len(result.stdout),
        "stdout_sha256": sha256(result.stdout).hexdigest(),
        "diagnostic": result.stderr.decode("utf-8", errors="replace").strip(),
        "text": (result.stdout.decode("utf-8", errors="replace").strip() if args[0] in ("i", "l", "t", "a") else ""),
    })
    return result.returncode, result.stdout


def make_ref(exe, name, method, encrypted, compressed, password, files):
    archive = DATA / (name + ".7z")
    archive.unlink(missing_ok=True)
    args = ["a", "-t7z", "-bd", "-mtm=off", "-mta=off", "-mtc=off", "-mmt=1",
            f"-p{password}", f"-m0={method}", "-mhe=" + ("on" if encrypted else "off"),
            "-mhc=" + ("on" if compressed else "off"), archive.name, *files]
    assert oracle(exe, args)[0] == 0


def key_props(power, salt=b"", iv=b""):
    if not salt and not iv:
        return bytes([power])
    lead = power | (128 if salt else 0) | (64 if iv else 0)
    sizes = ((len(salt) - bool(salt)) << 4) | (len(iv) - bool(iv))
    return bytes([lead, sizes]) + salt + iv


def handmade():
    raw = CORE["plain.bin"]
    long_password = "0123456789-Long-key-inert"
    outputs = {}
    properties = {
        "hand-zero-power": (key_props(0), ASCII),
        "hand-salt-only": (key_props(3, b"salt!"), ASCII),
        "hand-iv-only": (key_props(1, iv=b"\x55"), ASCII),
        "hand-salt-and-iv": (key_props(4, bytes(range(16)), bytes(range(16, 32))), UNICODE),
        "hand-unequal-geometry": (key_props(3, b"x", b"\x21\x43\x65\x87\x09"), ASCII),
        "hand-salt-nibble-without-flag": (b"\x43\x41saltIV", ASCII),
        "hand-iv-nibble-without-flag": (b"\x83\x14s1four", ASCII),
        "hand-direct-key": (key_props(63, b"12345678", b"IV"), long_password),
        "hand-direct-key-zero-extension": (key_props(63, b"S", b"I"), "a"),
        "hand-empty-password": (key_props(1, b"x", b"\x01"), ""),
    }
    for name, (props, password) in properties.items():
        packed = aes_encrypt(raw, props, password)
        outputs[name] = (create_archive(packed, plain_header(packed, raw, props)), password, password, raw)
    props, password = properties["hand-unequal-geometry"]
    packed = aes_encrypt(raw, props, password)
    with_padding = aes_encrypt(raw, props, password, b"\x9a")
    outputs["hand-nonzero-padding"] = (create_archive(with_padding, plain_header(with_padding, raw, props)),
                                     password, password, raw)
    duplicate = packed + bytes(16)
    outputs["hand-excess-packed"] = (create_archive(duplicate, plain_header(duplicate, raw, props)), password, password, None)
    cut = packed[:-1]
    outputs["hand-partial-cipher-block"] = (create_archive(cut, plain_header(cut, raw, props)), password, password, None)
    outputs["hand-zero-cipher-extent"] = (create_archive(b"", plain_header(b"", b"", props)), password, password, b"")
    packed_bad = bytes([packed[0] ^ 1]) + packed[1:]
    outputs["hand-packed-crc-bad"] = (create_archive(
        packed_bad, plain_header(packed_bad, raw, props, stored_pack_crc=crc(packed))), password, password, None)
    outputs["hand-plaintext-crc-bad"] = (create_archive(
        packed_bad, plain_header(packed_bad, raw, props, packed_crc=False)), password, password, None)
    outputs["hand-no-plaintext-crc"] = (create_archive(
        packed, plain_header(packed, raw, props, raw_crc=False)), password, password, raw)
    outputs["hand-folder-crc-only"] = (create_archive(
        packed, plain_header(packed, raw, props, crc_as_substream=False)), password, password, raw)
    outputs["hand-oversized-props"] = (create_archive(
        packed, plain_header(packed, raw, props + b"\x90")), password, password, None)
    outputs["hand-short-props"] = (create_archive(
        packed, plain_header(packed, raw, props[:1])), password, password, None)
    outputs["hand-truncated-iv"] = (create_archive(
        packed, plain_header(packed, raw, props[:-1])), password, password, None)
    no_opts = aes_encrypt(raw, b"\x00", password)
    for name, variant in (("hand-absent-props", None), ("hand-empty-props", b"")):
        outputs[name] = (create_archive(no_opts, plain_header(no_opts, raw, variant)), password, password, raw)
    hdr_props = key_props(3, b"meta", b"\x82")
    for title, data_password in (("hand-same-password", ASCII), ("hand-different-password", OTHER)):
        data_ciphertext = aes_encrypt(raw, props, data_password)
        hdr = plain_header(data_ciphertext, raw, props)
        hdr_ciphertext = aes_encrypt(hdr, hdr_props, ASCII)
        nh = b"\x17" + encode_stream(hdr_ciphertext, len(data_ciphertext), hdr, hdr_props)
        outputs[title] = (create_archive(data_ciphertext + hdr_ciphertext, nh), ASCII, data_password, raw)
    valid = outputs["hand-same-password"][0]
    outputs["hand-truncated-archive"] = (valid[:-1], ASCII, ASCII, None)
    next_crc_bad = bytearray(valid)
    next_crc_bad[-1] ^= 1
    outputs["hand-next-crc-bad"] = (bytes(next_crc_bad), ASCII, ASCII, None)
    return outputs


def known_answer():
    key = bytes.fromhex("603deb1015ca71be2b73aef0857d77811f352c073b6108d72d9810a30914dff4")
    iv = bytes.fromhex("000102030405060708090a0b0c0d0e0f")
    block = bytes.fromhex("6bc1bee22e409f96e93d7e117393172a")
    encoded = bytes.fromhex("f58c4c04d6e5f1ba779eabfb5f7bfbd6")
    assert cbc(block, key, iv, True) == encoded and cbc(encoded, key, iv) == block
    assert sha256(b"abc").hexdigest() == "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
    salted = aes_properties(key_props(4, bytes(range(16)), b"12345"))
    assert key_for(UNICODE, salted) == sha256(b"".join(
        salted.salt + UNICODE.encode("utf-16le") + index.to_bytes(8, "little") for index in range(16))).digest()


def describe(name, archive, folders, details):
    descriptions = []
    for layer, section, aes_metadata in zip(("header", "data"), folders, details):
        for folder in section:
            labels = [method.hex() for method, props in folder.coders]
            descriptions.append(dict(layer=layer, methods=labels, binds=folder.binds, unpack_sizes=folder.unpack,
                                     pack_pos=folder.pack_pos, pack_size=folder.pack_size, pack_crc=folder.pack_crc,
                                     folder_crc=folder.crc, substream_sizes=folder.substreams, substream_crc=folder.subcrcs))
        for raw, power, salt, iv, logical, packed, padding, key_hash in aes_metadata:
            descriptions.append(dict(layer=layer, properties=raw, cycles_power=power, salt=salt, iv=iv, logical=logical,
                                     packed=packed, decrypted_pad=padding, test_key_sha256=key_hash))
    return dict(name=name, next_header=read_next(archive)[1].hex(), description=descriptions)


def require_invalid(name, archive, header_password, data_password, expected=None):
    try:
        inspect(archive, header_password, data_password)
    except AssertionError as error:
        if expected is not None:
            assert error.args == (expected,), (name, error.args)
    else:
        raise AssertionError(f"Expected independent format or CRC failure for {name}.")


def main():
    if not __debug__:
        raise SystemExit("The fixture replay requires validation assertions to be enabled.")
    parser = ArgumentParser()
    parser.add_argument("--seven-zip", default="7zz", help="Path to the reference 7-Zip executable")
    parser.add_argument("--wsl-directory", help="Path to the scratch fixtures directory as seen by WSL")
    parser.add_argument("--distro", default="Ubuntu")
    parser.add_argument("--generate", action="store_true")
    parser.add_argument("--retain-reference", action="store_true")
    cli = parser.parse_args()
    DATA.mkdir(exist_ok=True)
    exe = [cli.seven_zip]
    if cli.wsl_directory:
        exe = ["wsl.exe", "-d", cli.distro, "--cd", cli.wsl_directory, "--", *exe]
    known_answer()
    for name, data in CORE.items():
        if cli.generate:
            (DATA / name).write_bytes(data)
        assert (DATA / name).read_bytes() == data
    assert oracle(exe, ["i"])[0] == 0
    evidence = []
    for name, (method, is_encrypted, compressed, password, files) in NORMAL.items():
        if cli.generate and not (cli.retain_reference and (DATA / (name + ".7z")).exists()):
            make_ref(exe, name, method, is_encrypted, compressed, password, files)
        filename = name + ".7z"
        archive = (DATA / filename).read_bytes()
        content, folders, details = inspect(archive, password, password)
        assert content == {item: CORE[item] for item in files}
        assert bool(folders[0]) == is_encrypted
        evidence.append(describe(name, archive, folders, details))
        assert oracle(exe, ["t", "-y", f"-p{password}", filename])[0] == 0
        read_status, listing = oracle(exe, ["l", "-slt", filename])
        assert (read_status != 0) == is_encrypted, name
        _, _, member_rows = listing.replace(b"\r\n", b"\n").partition(b"\n----------\n")
        names = [row[len(b"Path = "):] for row in member_rows.splitlines() if row.startswith(b"Path = ")]
        expected_names = [] if is_encrypted else sorted(item.encode("utf-8") for item in files)
        assert sorted(names) == expected_names, name
        wrong = oracle(exe, ["t", "-y", f"-p{WRONG}", filename])[0]
        assert (wrong == 0) == (name == "empty-data")
        for item, data in content.items():
            extracted = oracle(exe, ["x", "-so", "-y", f"-p{password}", filename, item])
            assert extracted == (0, data), (name, item, extracted[0])
        if name == "unicode-header":
            normalized = unicodedata.normalize("NFC", password)
            assert normalized != password
            assert oracle(exe, ["t", "-y", f"-p{normalized}", filename])[0] != 0
            sans_astral = password[:-1]
            assert oracle(exe, ["t", "-y", f"-p{sans_astral}", filename])[0] != 0
    specimens = handmade()
    for name, (archive, header_pw, data_pw, expected) in specimens.items():
        filename = name + ".7z"
        path = DATA / filename
        if cli.generate:
            path.write_bytes(archive)
        assert path.read_bytes() == archive, name
        if expected is not None:
            content, folders, details = inspect(archive, header_pw, data_pw)
            assert content == {"payload.bin": expected}, name
            evidence.append(describe(name, archive, folders, details))
        if not header_pw:
            status = oracle(exe, ["x", "-so", "-y", "-p", filename, "payload.bin"], stdin=b"\n")
        else:
            status = oracle(exe, ["x", "-so", "-y", f"-p{header_pw}", filename, "payload.bin"])
        if expected is not None and name != "hand-different-password":
            assert status == (0, expected), (name, status[0])
        if expected is None:
            if name == "hand-excess-packed":
                assert status == (0, CORE["plain.bin"]), name
            else:
                assert status[0] != 0, name
            if name == "hand-packed-crc-bad":
                with patch("format_probe.key_for", wraps=key_for) as derive:
                    require_invalid(name, archive, header_pw, data_pw, "stored pack CRC mismatch")
                    derive.assert_not_called()
            elif name == "hand-plaintext-crc-bad":
                require_invalid(name, archive, header_pw, data_pw, "decoded substream CRC mismatch")
            else:
                require_invalid(name, archive, header_pw, data_pw)
        if name == "hand-different-password":
            assert status[0] != 0
            assert oracle(exe, ["l", "-slt", f"-p{header_pw}", filename])[0] == 0
            assert oracle(exe, ["l", "-slt", f"-p{data_pw}", filename])[0] != 0
        if name in ("hand-no-plaintext-crc", "hand-folder-crc-only"):
            wrong = oracle(exe, ["x", "-so", "-y", f"-p{WRONG}", filename, "payload.bin"])
            assert len(wrong[1]) == len(expected) and wrong[1] != expected
            assert wrong[0] == 0
        if name in ("hand-different-password", "hand-folder-crc-only"):
            try:
                inspect(archive, header_pw, header_pw if name == "hand-different-password" else WRONG)
            except AssertionError:
                pass
            else:
                raise AssertionError(f"Expected independent CRC failure for {name}.")
    hashes = "".join(f"{sha256(path.read_bytes()).hexdigest()}  fixtures/{path.name}\n" for path in sorted(DATA.iterdir()) if path.is_file())
    hash_path = ROOT / "fixtures.sha256"
    if cli.generate:
        hash_path.write_text(hashes, encoding="utf-8")
    assert hash_path.read_text(encoding="utf-8") == hashes
    prefix = "generate" if cli.generate else "replay"
    (ROOT / f"{prefix}-oracle.json").write_text(json.dumps(CALLS, ensure_ascii=True, indent=2) + "\n", encoding="utf-8")
    (ROOT / "wire-observations.json").write_text(json.dumps(evidence, ensure_ascii=True, indent=2) + "\n", encoding="utf-8")
    print(f"Verified {len(NORMAL)} 7zz archives, {len(specimens)} synthetic archives, and {len(CALLS)} oracle calls.")
    print("Fixture hashes: " + str(len(hashes.splitlines())))


if __name__ == "__main__":
    main()
