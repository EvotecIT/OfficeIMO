"""Probe RAR5 filter order and optional data checksums with two reference readers."""

import argparse
import json
import os
from pathlib import Path
import subprocess

from wire_fixture_format import block, parse_outer, sha, tables, wrap
from wire_vectors import filter_marker

PREFIX = b"HDR"
LOW_RAW = bytes([255, 254, 253, 252])
LOW_FILTERED = bytes([1, 3, 6, 10])
HIGH_RAW = bytes([246, 251, 253, 236, 248])
HIGH_FILTERED = bytes([10, 20, 15, 28, 18])


def combine(low, high):
    return PREFIX + b"ab" + low + b"XYZ" + high + b"q!"


RAW = combine(LOW_RAW, HIGH_RAW)
BOTH = combine(LOW_FILTERED, HIGH_FILTERED)
CHOICES = {
    "both_at_target": BOTH,
    "high_only": combine(LOW_RAW, HIGH_FILTERED),
    "low_only": combine(LOW_FILTERED, HIGH_RAW),
    "neither": RAW,
}


def probe(*command, cwd=None):
    run = subprocess.run([str(arg) for arg in command], capture_output=True, timeout=30, cwd=cwd)
    return {
        "exit": run.returncode,
        "stdout_hex": run.stdout.hex(),
        "stdout_sha256": sha(run.stdout),
        "stdout_length": len(run.stdout),
        "stderr": run.stderr.decode("utf-8", errors="replace").strip(),
        "exact_case": next((name for name, expected in CHOICES.items() if expected == run.stdout), None),
    }


def read_archive(archive, rar, bsdtar):
    tar_input = str(archive)
    if bsdtar.suffix.lower() == ".exe" and os.name != "nt":
        tar_input = subprocess.check_output(["wslpath", "-w", tar_input], text=True).strip()
    return {
        "rar_t": probe(rar, "t", "-cfg-", "-p-", archive.name, cwd=archive.parent),
        "rar_p": probe(rar, "p", "-cfg-", "-inul", "-p-", archive.name, cwd=archive.parent),
        "bsdtar": probe(bsdtar, "-xOf", tar_input),
    }


def record_filter_order(name, descriptors, with_crc, rar, bsdtar, output):
    vectors = tables([*RAW, 256])

    def encode(bits):
        bits.literal(PREFIX)
        for offset, size, channels in descriptors:
            filter_marker(bits, 0, offset, size, channels=channels)
        bits.literal(RAW[len(PREFIX):])

    packed, trace = block(vectors, encode)
    archive = output / (name + ".rar")
    data = wrap(packed, BOTH, checksum=with_crc)
    archive.write_bytes(data)
    answer = {
        "archive": archive.name,
        "archive_sha256": sha(data),
        "packed_sha256": sha(packed),
        "descriptors": [{"relative_start": offset, "size": size, "channels": channels}
                        for offset, size, channels in descriptors],
        "has_expected_crc": with_crc,
        "trace": trace,
        **read_archive(archive, rar, bsdtar),
    }
    for oracle in ("rar_p", "bsdtar"):
        result = answer[oracle]
        print(name, oracle, result["exit"], result["stdout_hex"], result["exact_case"], flush=True)
    print(name, "rar_t", answer["rar_t"]["exit"], flush=True)
    return answer


def record_checksum_presence(rar, bsdtar, output):
    expected = b"RAR5 " + b"q" * 35 + b"\n"
    vectors = tables([*b"RAR5 q\n", 278], distance=[0])

    def encode(bits):
        bits.literal(b"RAR5 q")
        bits.symbol("main", 278)
        bits.add("new match length suffix", 0, 3)
        bits.symbol("distance", 0)
        bits.literal(b"\n")

    packed, trace = block(vectors, encode)
    results = []
    for name, with_crc in (("known-size-with-crc32.rar", True),
                           ("known-size-without-data-checksum.rar", False)):
        archive = output / name
        data = wrap(packed, expected, checksum=with_crc)
        archive.write_bytes(data)
        header = parse_outer(data)
        if header["has_crc32"] != with_crc or header["extra_hex"] or not header["known_size"]:
            raise ValueError(f"Unexpected RAR5 header for {name}")
        readers = read_archive(archive, rar, bsdtar)
        if readers["rar_t"]["exit"] != 0 or any(
                readers[reader]["exit"] != 0 or readers[reader]["stdout_hex"] != expected.hex()
                for reader in ("rar_p", "bsdtar")):
            raise ValueError(f"Reader output differs from the expected payload for {name}")
        results.append({
            "archive": name,
            "archive_sha256": sha(data),
            "packed_sha256": sha(packed),
            "outer_header": header,
            "expected_sha256": sha(expected),
            "trace": trace,
            **readers,
        })
        print(name, sha(data), sha(expected), flush=True)
    return results


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--rar", type=Path, required=True)
    parser.add_argument("--bsdtar", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    rar = args.rar.resolve(strict=True)
    bsdtar = args.bsdtar.resolve(strict=True)
    output = args.out.resolve()
    output.mkdir(parents=True)

    forward = [(2, 4, 1), (9, 5, 2)]
    reverse = list(reversed(forward))
    rows = [
        record_filter_order("forward-with-crc", forward, True, rar, bsdtar, output),
        record_filter_order("reverse-with-crc", reverse, True, rar, bsdtar, output),
        record_filter_order("reverse-without-crc", reverse, False, rar, bsdtar, output),
    ]
    control = rows[0]
    if control["rar_t"]["exit"] != 0:
        raise ValueError(f'RAR test failed for forward-with-crc: {control["rar_t"]["exit"]}')
    for oracle in ("rar_p", "bsdtar"):
        result = control[oracle]
        if result["exit"] != 0 or result["stdout_hex"] != BOTH.hex():
            raise ValueError(f'{oracle} did not reproduce forward-with-crc: exit {result["exit"]}, '
                             f'bytes {result["stdout_hex"]}')
    evidence = {
        "oracles": {"rar_sha256": sha(rar.read_bytes()), "bsdtar_sha256": sha(bsdtar.read_bytes())},
        "current_raw_position": len(PREFIX),
        "plaintext_choices": {key: {"hex": value.hex(), "sha256": sha(value)} for key, value in CHOICES.items()},
        "filter_order": rows,
        "checksum_presence": record_checksum_presence(rar, bsdtar, output),
    }
    (output / "evidence.json").write_text(json.dumps(evidence, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
