#!/usr/bin/env python3
"""Replay the retained name precedence and PAX deletion controls."""
import argparse
import hashlib
from pathlib import Path
import subprocess

from sparse_wire import archive, pax_records, record


def sha(data):
    return hashlib.sha256(data).hexdigest()


def write_cases(source, output):
    output.mkdir()
    for version in ("0.1", "1.0"):
        name = f"hand-{version}-path-conflict.tar"
        data = (source / name).read_bytes()
        (output / name).write_bytes(data)
        size = int(data[124:136].strip(b"\0 "), 8)
        records = data[512:512 + size].splitlines(keepends=True)
        sparse = next(i for i, line in enumerate(records) if b" GNU.sparse.name=" in line)
        path = next(i for i, line in enumerate(records) if b" path=" in line)
        if sparse >= path:
            raise RuntimeError(f"Unexpected PAX record order in {name}")
        records[sparse], records[path] = records[path], records[sparse]
        swapped = data[:512] + b"".join(records) + data[512 + size:]
        (output / f"hand-{version}-path-before-sparse-name.tar").write_bytes(swapped)
    for location, kind in (("local", b"x"), ("global", b"g")):
        pax = record("PaxHeader", kind, pax_records([("GNU.sparse.map", "")]))
        data = archive([pax, record("dense.txt", b"0", b"Dense PAX record\n")])
        (output / f"hand-dense-{location}-sparse-deletion.tar").write_bytes(data)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replay", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--gnu-tar", type=Path, required=True)
    parser.add_argument("--bsdtar", type=Path, required=True)
    args = parser.parse_args()
    gnu_tar = args.gnu_tar.resolve(strict=True)
    bsdtar = args.bsdtar.resolve(strict=True)
    output = args.output.resolve()
    write_cases(args.replay / "fixtures", output)
    for path in sorted(output.glob("*.tar")):
        dense = path.name.startswith("hand-dense-")
        member = "dense.txt" if dense else "docs/probe.bin"
        print(sha(path.read_bytes()), path.name)
        for tar, expected_exit in ((gnu_tar, 2 if dense else 0), (bsdtar, 0)):
            listing = subprocess.run([tar, "-tf", path.name], cwd=output, capture_output=True, timeout=30)
            result = subprocess.run([tar, "-xOf", path.name, member], cwd=output, capture_output=True, timeout=30)
            expected_sha = (sha(b"Dense PAX record\n") if dense
                            else "ac3a559cdffe08f2e5988e893515059675b9297ef1d679d0bf792dcfd4196764")
            expected_names = [member] if dense else [member, "tail.txt"]
            if (listing.returncode != expected_exit or result.returncode != expected_exit
                    or listing.stdout.decode("ascii").splitlines() != expected_names
                    or sha(result.stdout) != expected_sha):
                raise RuntimeError(f"Independent {tar.name} result differs for {path.name}")
            print(f"  {tar.name}: {expected_exit}, {expected_sha}")


if __name__ == "__main__":
    main()
