"""Independent observation of synthetic RAR5 crypto structure and transformations."""
from functools import lru_cache
import hashlib
import hmac
import json
from pathlib import Path
import struct
import subprocess
import sys
import zlib

from bake import DEFAULT_CASES, ROOT, run, sha


def require(condition, message):
    if not condition:
        raise ValueError(message)


def vint(raw, start, max_bytes=10):
    value = 0
    for offset in range(max_bytes):
        require(start + offset < len(raw), "truncated vint")
        digit = raw[start + offset]
        require(offset < 9 or digit < 2, "oversized vint")
        value |= (digit & 127) << (7 * offset)
        if digit < 128:
            return value, start + offset + 1
    raise ValueError("vint exceeds its field")


def bounded_slice(raw, start, count):
    require(0 <= start <= len(raw) and 0 <= count <= len(raw) - start, "truncated slice")
    return raw[start:start + count]


def block_header(raw):
    size, body = vint(raw, 4, 3)
    require(0 < size < (1 << 21), "invalid header body size")
    end = body + size
    require(end <= len(raw), "truncated logical header")
    wanted = int.from_bytes(raw[:4], "little")
    require(zlib.crc32(raw[4:end]) == wanted, "header CRC-32 mismatch")
    kind, cursor = vint(raw, body)
    flags, cursor = vint(raw, cursor)
    extra_size, cursor = vint(raw, cursor) if flags & 1 else (0, cursor)
    data_size, cursor = vint(raw, cursor) if flags & 2 else (0, cursor)
    require(cursor + extra_size <= end, "extra area overlaps main header fields")
    return kind, flags, cursor, end - extra_size, end, data_size


def cipher(key, iv, raw, decrypt=True):
    require(len(key) == 32 and len(iv) == 16 and len(raw) % 16 == 0, "invalid CBC input")
    return subprocess.run(
        ["openssl", "enc", "-aes-256-cbc", "-d" if decrypt else "-e", "-nopad", "-K", key.hex(), "-iv", iv.hex()],
        input=raw,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        check=True,
        timeout=4,
    ).stdout


def round16(size):
    return (size + 15) // 16 * 16


def xor_fold(raw, width):
    out = bytearray(width)
    for index, value in enumerate(raw):
        out[index % width] ^= value
    return bytes(out)


@lru_cache(maxsize=256)
def candidate_values(password_bytes, salt, count):
    require(0 <= count <= 20, "reference fixture KDF exceeds its observer limit")
    iterations = 1 << count
    out = {}
    u = hmac.digest(password_bytes, salt + b"\x00\x00\x00\x01", "sha256")
    acc = bytearray(u)
    for index in range(1, iterations + 65):
        if index >= iterations:
            out[index - iterations] = bytes(acc)
        if index < iterations + 64:
            u = hmac.digest(password_bytes, u, "sha256")
            for j, value in enumerate(u):
                acc[j] ^= value
    require(out[0] == hashlib.pbkdf2_hmac("sha256", password_bytes, salt, iterations, 32),
            "candidate loop does not match PBKDF2 block 1")
    return out


def password_material(enc, password):
    candidates = candidate_values(password.encode("utf-8"), enc["salt"], enc["count"])
    check_result = None
    if enc["check"]:
        first8 = enc["check"][:8]
        trailer = enc["check"][8:]
        require(hashlib.sha256(first8).digest()[:4] == trailer, "password-check checksum mismatch")
        offsets = [offset for offset, value in candidates.items() if xor_fold(value, 8) == first8]
        require(len(offsets) == 1, f"password check did not match unique candidate round: {offsets}")
        check_result = offsets[0]
    return candidates, check_result


def encryption_record(data, file_record):
    version, offset = vint(data, 0)
    flags, offset = vint(data, offset)
    size = 17 + (16 if file_record else 0) + (12 if flags & 1 else 0)
    require(version == 0 and not flags & ~(3 if file_record else 1), "unsupported encryption profile")
    require(len(data) - offset == size, "unexpected encryption record length")
    kdf_count = data[offset]
    salt = data[offset + 1:offset + 17]
    iv = data[offset + 17:offset + 33] if file_record else b""
    check = data[-12:] if flags & 1 else b""
    return dict(version=version, flags=flags, count=kdf_count, salt=salt, iv=iv, check=check)


def extras(raw, cursor, end):
    found = {}
    while cursor < end:
        size, next_pos = vint(raw, cursor)
        tail = next_pos + size
        require(next_pos < tail <= end, "extra record out of range")
        extra_type, start = vint(raw, next_pos)
        require(extra_type not in found, "duplicate extra record in narrow research profile")
        require(start <= tail, "extra record type overran its range")
        found[extra_type] = raw[start:tail]
        cursor = tail
    return found


def member(raw, cursor, extra, end):
    flags, cursor = vint(raw, cursor)
    plain_size, cursor = vint(raw, cursor)
    _, cursor = vint(raw, cursor)
    if flags & 2:
        cursor += 4
    crc = bounded_slice(raw, cursor, 4) if flags & 4 else b""
    cursor += len(crc)
    compression, cursor = vint(raw, cursor)
    host, cursor = vint(raw, cursor)
    name_size, cursor = vint(raw, cursor)
    require(cursor + name_size == extra and host == 1, "unexpected file header body")
    name = bounded_slice(raw, cursor, name_size).decode("utf-8")
    fields = extras(raw, extra, end)
    enc = encryption_record(fields[1], True) if 1 in fields else None
    blake = fields.get(2, b"")
    require(not blake or len(blake) == 33 and blake[0] == 0, "invalid BLAKE2sp field")
    return dict(name=name, flags=flags, plain_size=plain_size, compression=compression, crc=crc,
                blake=blake[1:], encryption=enc)


def blake2sp(raw):
    params = dict(fanout=8, depth=2, leaf_size=0, inner_size=32)
    leaves = [hashlib.blake2s(**params, node_offset=index, last_node=index == 7) for index in range(8)]
    for index in range(0, len(raw), 64):
        leaves[index // 64 % 8].update(raw[index:index + 64])
    root = hashlib.blake2s(**params, node_depth=1, last_node=True)
    for leaf in leaves:
        root.update(leaf.digest())
    return root.digest()


def inspect(raw, password, expected, clear_compressed):
    require(raw[:8] == b"Rar!\x1a\x07\x01\x00", "not a RAR5 fixture")
    require(len(raw) < 65536, "native synthetic fixture exceeds observer bound")
    cursor = 8
    global_enc = None
    global_observation = None
    header_observations = []
    members = []
    last = -1
    while cursor < len(raw):
        iv = b""
        if global_enc:
            iv = bounded_slice(raw, cursor, 16)
            first = cipher(global_enc, iv, bounded_slice(raw, cursor + 16, 16))
            header_size, body = vint(first, 4, 3)
            header_crypt_size = round16(body + header_size)
            require(16 <= header_crypt_size < 4096, "encrypted header outside synthetic scope")
            plain = cipher(global_enc, iv, bounded_slice(raw, cursor + 16, header_crypt_size))
            physical_size = header_crypt_size + 16
        else:
            plain = raw[cursor:]
            physical_size = 0
        kind, flags, data, extra, end, packed = block_header(plain)
        physical_size = physical_size or end
        payload_start = cursor + physical_size
        packed_bytes = bounded_slice(raw, payload_start, packed)
        header_observations.append(dict(kind=kind, offset=cursor, payloadStart=payload_start,
                                        packed=packed, headerBytes=end, headerPadding=plain[end:physical_size - len(iv)].hex()))
        if kind == 4:
            require(cursor == 8 and flags == 0, "invalid position for crypto header")
            enc = encryption_record(plain[data:extra], False)
            candidates, check_offset = password_material(enc, password)
            global_enc = candidates[0]
            global_observation = dict(flags=enc["flags"], exponent=enc["count"], checkExtraRounds=check_offset)
        elif kind == 1:
            archive_flags, consumed = vint(plain, data)
            require(archive_flags == 0 and consumed == extra, "fixture is not standalone non-solid")
        elif kind == 2:
            file = member(plain, data, extra, end)
            file_plain = expected[file["name"]]
            require(file["plain_size"] == len(file_plain), "unpacked extent disagrees with source")
            method = file["compression"] >> 7 & 7
            version = file["compression"] & 63
            require(version == 0 and not file["compression"] & 64 and method in (0, 3), "unqualified compression layout")
            compressed = file_plain if method == 0 else clear_compressed or packed_bytes
            crc = zlib.crc32(file_plain).to_bytes(4, "little")
            blake = blake2sp(file_plain)
            enc = file["encryption"]
            if enc:
                candidates, check_offset = password_material(enc, password)
                unpacked_cipher_bytes = cipher(candidates[0], enc["iv"], packed_bytes)
                require(len(packed_bytes) == round16(len(compressed)), "CBC size is not round-up")
                require(unpacked_cipher_bytes[:len(compressed)] == compressed, "base PBKDF2 key did not yield reference bytes")
                padding = unpacked_cipher_bytes[len(compressed):]
                if enc["flags"] & 2:
                    matches = [offset for offset, key in candidates.items() if
                               (not file["crc"] or xor_fold(hmac.digest(key, crc, "sha256"), 4) == file["crc"]) and
                               (not file["blake"] or hmac.digest(key, blake, "sha256") == file["blake"])]
                    require(len(matches) == 1, f"tweaked checksum did not match unique candidate round: {matches}")
                    tweak_offset = matches[0]
                else:
                    require(not file["crc"] or file["crc"] == crc, "plain CRC mismatch")
                    require(not file["blake"] or file["blake"] == blake, "plain BLAKE2sp mismatch")
                    tweak_offset = None
                file_crypto = dict(flags=enc["flags"], exponent=enc["count"], checkExtraRounds=check_offset,
                                   tweakExtraRounds=tweak_offset, paddingBytes=len(padding),
                                   paddingZeros=not any(padding))
            else:
                require(not file["crc"] or file["crc"] == crc, "plain CRC mismatch")
                require(not file["blake"] or file["blake"] == blake, "plain BLAKE2sp mismatch")
                require(packed_bytes == compressed, "clear packed data does not equal source")
                file_crypto = None
            members.append(dict(name=file["name"], method=method, version=version, logicalPacked=len(compressed),
                                storedPacked=packed, unpacked=file["plain_size"], expectedSha256=sha(file_plain),
                                crcPresent=bool(file["crc"]), blakePresent=bool(file["blake"]), crypto=file_crypto))
        elif kind == 5:
            require(payload_start == len(raw) and packed == 0, "bad fixture end")
        else:
            raise ValueError(f"unqualified record kind {kind}")
        cursor = payload_start + packed
        last = kind
    require(last == 5, "no end record")
    return dict(archiveCrypto=global_observation, headers=header_observations, members=members)


def main(root):
    expected = {name: (root / name).read_bytes() for name in
                ("stored.bin", "aligned.bin", "empty.bin", "block-edge.bin", "compressed.bin")}
    clear_bytes = (root / "clear-compressed.rar").read_bytes()
    clear_case = inspect(clear_bytes, "", expected, None)
    reference = next(header for header in clear_case["headers"] if header["kind"] == 2)
    compressed = bounded_slice(clear_bytes, reference["payloadStart"], reference["packed"])
    report = {}
    archives = {}
    for case, protection, _, _, password, names in DEFAULT_CASES:
        raw = (root / (case + ".rar")).read_bytes()
        details = inspect(raw, password, expected, compressed)
        for member in names:
            result = run("unrar", ["p", "-cfg-", "-inul", "-p" + password, case + ".rar", member], root)
            require(result.stdout == expected[member], f"native oracle bytes differ for {case}/{member}")
        report[case] = details
        archives[case] = sha(raw)
    (root / "observations.json").write_text(json.dumps(report, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    manifest = {"archives": archives, "plain": {name: sha(data) for name, data in expected.items()}}
    (root / "digest-manifest.json").write_text(json.dumps(manifest, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    print(f"Verified {len(archives)} RAR5 archives and {sum(len(item['members']) for item in report.values())} native member outputs")


if __name__ == "__main__":
    require(sys.flags.optimize == 0 and len(sys.argv) == 2, "run without Python optimization and supply the corpus directory")
    main(Path(sys.argv[1]).absolute())
