#!/usr/bin/env python3
"""Replay the retained name precedence, PAX deletion and sparse version controls."""
import argparse
import hashlib
from pathlib import Path
import subprocess

from replay import oracle_environment, qualified_tools
from sparse_wire import archive, pax_records, record, sparse_records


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
    extent = [("GNU.sparse.offset", 1), ("GNU.sparse.numbytes", 3)]
    deletions = [("GNU.sparse.offset", ""), ("GNU.sparse.numbytes", "")]
    extent_cases = (
        ("0.1", "empty", deletions),
        ("0.1", "deleted", extent + deletions),
        ("0.1", "competing", extent),
        ("1.0", "deleted", extent + deletions),
        ("1.0", "competing", extent + deletions[:1]),
    )
    for version, label, fields in extent_cases:
        member = sparse_records(version, 12, [(4, 3), (12, 0)], b"ABC", extra_pax=fields)
        data = archive([member, record("tail.txt", b"0", b"tail")])
        (output / f"hand-{version}-{label}-extent-fields.tar").write_bytes(data)


def verify_single_version(source, output, gnu_tar, bsdtar, env):
    name = "hand-1.2-unknown-single-version.tar"
    original = (source / "hand-1.0-leading-zero-number.tar").read_bytes()
    marker = b" GNU.sparse.minor=0\n"
    if original.count(marker) != 1:
        raise RuntimeError(f"Unexpected sparse version record in {name}")
    data = original.replace(marker, b" GNU.sparse.minor=2\n")
    digest = sha(data)
    if digest != "739e64e59141e7d1195442e2f401409f62b94d666e148eb91c3089786f49c43e":
        raise RuntimeError(f"Retained fixture digest differs for {name}")
    (output / name).write_bytes(data)
    gnu = subprocess.run([gnu_tar, "-tf", name], cwd=output, env=env, capture_output=True, timeout=30)
    bsd = subprocess.run([bsdtar, "-tf", name], cwd=output, env=env, capture_output=True, timeout=30)
    if gnu.returncode != 0 or gnu.stdout.splitlines() != [b"docs/probe.bin", b"tail.txt"]:
        raise RuntimeError(f"Independent {gnu_tar.name} listing differs for {name}")
    if (bsd.returncode != 1 or bsd.stdout.splitlines() != [b"docs/probe.bin", b"tail.txt"]
            or b"Unrecognized GNU sparse file format" not in bsd.stderr):
        raise RuntimeError(f"Independent {bsdtar.name} listing differs for {name}")
    print(digest, name)
    print(f"  {gnu_tar.name}: 0, listed sparse member and tail")
    print(f"  {bsdtar.name}: 1, listed sparse member and tail, reported unsupported format")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replay", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--gnu-tar", type=Path, required=True)
    parser.add_argument("--bsdtar", type=Path, required=True)
    args = parser.parse_args()
    tools = qualified_tools(args.gnu_tar, args.bsdtar)
    gnu_tar, bsdtar = tools['gnu'], tools['bsd']
    output = args.output.resolve()
    env = oracle_environment()
    write_cases(args.replay / "fixtures", output)
    for path in sorted(output.glob("*.tar")):
        dense = path.name.startswith("hand-dense-")
        extent_control = path.name.endswith("-extent-fields.tar")
        member = "dense.txt" if dense else "docs/probe.bin"
        expected_sha = "ac3a559cdffe08f2e5988e893515059675b9297ef1d679d0bf792dcfd4196764"
        if dense:
            expected_sha = sha(b"Dense PAX record\n")
        elif extent_control:
            expected_sha = sha(bytes(4) + b"ABC" + bytes(5))
        print(sha(path.read_bytes()), path.name)
        for tar, expected_exit in ((gnu_tar, 2 if dense or extent_control else 0), (bsdtar, 0)):
            listing = subprocess.run([tar, "-tf", path.name], cwd=output, env=env, capture_output=True, timeout=30)
            result = subprocess.run([tar, "-xOf", path.name, member], cwd=output, env=env, capture_output=True, timeout=30)
            expected_names = [member] if dense else [member, "tail.txt"]
            if (listing.returncode != expected_exit or result.returncode != expected_exit
                    or listing.stdout.decode("ascii").splitlines() != expected_names
                    or sha(result.stdout) != expected_sha):
                raise RuntimeError(f"Independent {tar.name} result differs for {path.name}")
            if dense and tar == gnu_tar:
                diagnostic = b"Malformed extended header: invalid GNU.sparse.map="
                if diagnostic not in listing.stderr or diagnostic not in result.stderr:
                    raise RuntimeError(f"Independent {tar.name} did not report the expected sparse diagnostic for {path.name}")
            if not dense:
                alternate = subprocess.run([tar, "-xOf", path.name, "docs/posix.bin"], cwd=output, env=env,
                                           capture_output=True, timeout=30)
                if alternate.returncode == 0 or alternate.stdout:
                    raise RuntimeError(f"Independent {tar.name} selected docs/posix.bin in {path.name}")
            print(f"  {tar.name}: {expected_exit}, {expected_sha}")
    verify_single_version(args.replay / "fixtures", output, gnu_tar, bsdtar, env)


if __name__ == "__main__":
    main()
