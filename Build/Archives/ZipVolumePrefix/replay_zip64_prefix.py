import hashlib
import json
import os
from pathlib import Path
import struct
import subprocess
import sys
import zipfile
import zlib

def require(ok, label):
    if not ok:
        raise ValueError(label)


def digest(data):
    return hashlib.sha256(data).hexdigest()


require(sys.flags.optimize == 0 and len(sys.argv) == 5,
        "Supply fresh scratch, 7zz, unzip and Windows bsdtar paths without Python optimization")
root, sevenzip, unzip, bsdtar = (Path(arg).resolve() for arg in sys.argv[1:])
require(not root.exists(), "Use a fresh scratch path")
provided = Path(__file__).resolve().parents[3] / "Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZipVolumePrefix"
pinned_oracles = {
    "7zz": (sevenzip, "f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5"),
    "unzip": (unzip, "b582f2d782989a4d0105284b8032b076222eb29a6c141b5c53b792c864199396"),
    "bsdtar": (bsdtar, "a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e"),
}
for name, (path, expected_hash) in pinned_oracles.items():
    require(digest(path.read_bytes()) == expected_hash, f"Incorrect {name} executable")
expected = b"".join(hashlib.sha256(struct.pack("<I", i)).digest() + b"Zip!Zip!" for i in range(8192))
opaque_prefix = b"MZ" + bytes(191)
end_signature = b"PK\x05\x06"
end64_signature = b"PK\x06\x06"
locator_signature = b"PK\x06\x07"
directory_signature = b"PK\x01\x02"
local_signature = b"PK\x03\x04"
masks = (0xffff, 0xffff, 0xffff, 0xffff, 0xffffffff, 0xffffffff)

# Decode four physical addresses directly from native Info-ZIP records to build one-disk absolute replacements.
parts = [(provided / "native-stream" / ("stream.z%02d" % number)).read_bytes() for number in range(1, 5)]
parts.append((provided / "native-stream" / "stream.zip").read_bytes())
disk_positions = [sum(len(part) for part in parts[:index]) for index in range(len(parts))]
native = b"".join(parts)
native_end = len(native) - 22
classic = struct.unpack_from("<4s4HIIH", native, native_end)
locator = struct.unpack_from("<4sIQI", native, native_end - 20)
require(classic[0] == end_signature and classic[1:5] == (4, 4, 1, 1)
        and classic[-1] == 0 and locator[0] == locator_signature and locator[1] == 4 and locator[3] == 5,
        "Native split fixture tail")
native_zip64 = disk_positions[locator[1]] + locator[2]
wide = struct.unpack_from("<4sQHHIIQQQQ", native, native_zip64)
require(wide[0] == end64_signature and wide[1] == 44 and wide[4:8] == (4, 4, 1, 1), "Native V1 ZIP64")
native_directory = disk_positions[wide[5]] + wide[9]
directory = struct.unpack_from("<4s6H3I5H2I", native, native_directory)
require(directory[0] == directory_signature and directory[13] == 0 and directory[-1] == 4, "Native member start")
require(native[:4] == b"PK\x07\x08" and native[4:8] == local_signature, "Native split marker")

def produce(prefix, masked):
    rebased = bytearray(prefix + native[4:])
    delta = len(prefix) - 4
    local_start = directory[-1] + delta
    central_start = native_directory + delta
    end64_start = native_zip64 + delta
    classic_start = native_end + delta
    struct.pack_into("<H", rebased, central_start + 34, 0)
    struct.pack_into("<I", rebased, central_start + 42, local_start)
    struct.pack_into("<IIQQQQ", rebased, end64_start + 16, 0, 0, 1, 1, wide[8], central_start)
    struct.pack_into("<IQI", rebased, classic_start - 16, 0, end64_start, 1)
    ordinary = (0, 0, 1, 1, wide[8], central_start)
    struct.pack_into("<4HII", rebased, classic_start + 4, *(masks if masked else ordinary))
    return bytes(rebased)

def inspect(data, prefix, masked):
    end_at = len(data) - 22
    classic = struct.unpack_from("<4s4HIIH", data, end_at)
    all_terminal_ends = [
        index for index in range(max(0, len(data) - 65557), end_at + 1)
        if data[index:index+4] == end_signature
        and index + 22 + struct.unpack_from("<H", data, index + 20)[0] == len(data)
    ]
    require(all_terminal_ends == [end_at], "Unique terminal classic EOCD")
    require(classic[0] == end_signature and classic[-1] == 0, "Classic EOCD")
    loc_at = end_at - 20
    loc = struct.unpack_from("<4sIQI", data, loc_at)
    end64_at = loc[2]
    require(loc[0] == locator_signature and loc[1] == 0 and loc[3] == 1 and end64_at + 56 == loc_at,
            "Absolute ZIP64 locator and tight record extent")
    info = struct.unpack_from("<4sQHHIIQQQQ", data, end64_at)
    require(info[0] == end64_signature and info[1] == 44 and info[4:8] == (0, 0, 1, 1), "ZIP64 V1 fields")
    require(classic[1:7] == (masks if masked else info[4:]), "Classic mirrors or exact sentinels")
    central_at = info[-1]
    central = struct.unpack_from("<4s6H3I5H2I", data, central_at)
    require(info[-2] == 47 and central_at + info[-2] == end64_at and central[0] == directory_signature,
            "Absolute central start and exact span")
    flags, method, crc, packed, expanded = central[3], central[4], central[7], central[8], central[9]
    require(flags == 0 and method == 8 and central[10:14] == (1, 0, 0, 0) and data[central_at+46:central_at+47] == b"-",
            "Classic central member metadata, no extra or comment and disk zero")
    local_at = central[-1]
    local = struct.unpack_from("<4s5H3I2H", data, local_at)
    require(local_at == len(prefix) and data[:local_at] == prefix and local[0] == local_signature,
            "Absolute local offset starts after exact opaque prefix")
    require(local[2:4] == (flags, method) and local[6:9] == (crc, 0xffffffff, 0xffffffff)
            and local[9:11] == (1, 20) and data[local_at+30:local_at+31] == b"-", "Local name, flags and size fields")
    require(struct.unpack_from("<HHQQ", data, local_at + 31) == (1, 16, expanded, packed),
            "One local ZIP64 extra contains exactly two authoritative sizes")
    body_at = local_at + 51
    require(body_at + packed == central_at, "Packed member ends at central directory with no descriptor")
    decoder = zlib.decompressobj(-15)
    plaintext = decoder.decompress(data[body_at:body_at+packed]) + decoder.flush()
    require(decoder.eof and not decoder.unused_data and not decoder.unconsumed_tail, "Exact Deflate framing")
    require(len(plaintext) == expanded and zlib.crc32(plaintext) == crc and plaintext == expected,
            "Independent full plaintext and CRC")
    if not masked:
        require(data[end_at - classic[5]:end_at - classic[5] + 4] != directory_signature,
                "Unmasked case cannot admit a second classic directory interpretation")
    return {"prefixBytes": len(prefix), "memberHeader": local_at, "packedStart": body_at,
            "centralStart": central_at, "zip64End": end64_at, "locator": loc_at, "classicEnd": end_at,
            "packedBytes": packed, "expandedBytes": expanded, "crc32": f"{crc:08x}",
            "sha256": digest(data), "plaintextSha256": digest(plaintext)}

report = {"nativeParts": [digest(part) for part in parts], "observations": {}}
expected_archives = {
    "zip64-prefix-adjusted": "717b7edcbd302220a50ecfa44846b811c169e409579a36cfce4886214df46900",
    "zip64-prefix-adjusted-masked": "6fcbf358bfb33174acdbfc926c43777227ae269918a303843341ee9ab93e4344",
}
require(digest((provided / "zip64-prefix" / "adjusted.zip").read_bytes()) == expected_archives["zip64-prefix-adjusted"],
        "Frozen prefixed fixture has changed")
root.mkdir()
env = {name: value for name, value in os.environ.items() if name not in ("ZIPOPT", "UNZIPOPT")}
env.update(LC_ALL="C.UTF-8", TZ="UTC")
for case, prefix, masked in (("zip64-offset-zero", b"", False), ("zip64-prefix-adjusted", opaque_prefix, False),
                             ("zip64-prefix-adjusted-masked", opaque_prefix, True)):
    data = produce(prefix, masked)
    proof = inspect(data, prefix, masked)
    if case in expected_archives:
        require(digest(data) == expected_archives[case], f"Independent byte rebuild of {case} did not match")
    location = root / case
    location.mkdir()
    rebuilt = location / "test.zip"
    rebuilt.write_bytes(data)
    extracts = {}
    for kind, args in (("7zz", ["x", "-so", "test.zip"]), ("bsdtar", ["-xOf", "test.zip"]),
                       ("unzip", ["-p", "test.zip"])):
        exe = pinned_oracles[kind][0]
        observation = subprocess.run([exe, *args], cwd=location, env=env, stdin=subprocess.DEVNULL,
                                     capture_output=True, timeout=15, check=False)
        require(observation.returncode == 0 and observation.stdout == expected,
                f"{kind} did not independently verify {case}: {observation.returncode} {observation.stderr!r}")
        extracts[kind] = {"exit": observation.returncode, "sha256": digest(observation.stdout),
                          "stderr": observation.stderr.decode("utf-8", "replace")}
    with zipfile.ZipFile(rebuilt) as jar:
        require(jar.namelist() == ["-"] and jar.read("-") == expected and jar.testzip() is None,
                "Python ZIP reader did not independently verify the rebuilt member")
    extracts["Python zipfile"] = {"exit": 0, "sha256": digest(expected)}
    report["observations"][case] = {"wire": proof, "extracts": extracts}
    print(json.dumps({"case": case, **proof, "readers": list(extracts)}))
(root / "independent-proof.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
