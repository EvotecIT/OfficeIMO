"""Reproduce the 7z split and inert-prefix envelope evidence."""
import argparse
import hashlib
import json
import shlex
import shutil
import struct
import subprocess
import zlib
from pathlib import Path


ROOT = Path(__file__).resolve().parent
FIXTURES = ROOT / "fixtures"
MAGIC = bytes.fromhex("37 7a bc af 27 1c")
ARCHIVE_START = MAGIC + b"\x00\x04"
SOURCE = "a-data.bin"
COMMANDS = []
MIB8 = 8 * 1024 * 1024
MANUAL = ["-mmt=1", "-mtm=off", "-mtc=off", "-mta=off"]


def sha(data):
    return hashlib.sha256(data).hexdigest()


def pseudo(label, length):
    return hashlib.shake_256(label.encode("ascii")).digest(length)


def write(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.is_file() and path.read_bytes() == data:
        return path
    path.write_bytes(data)
    path.chmod(0o644)
    return path


def path_arg(path):
    return path.relative_to(FIXTURES).as_posix()


def run(z, *arguments, cwd=FIXTURES):
    argv = [z, *arguments]
    result = subprocess.run(argv, cwd=cwd, stdin=subprocess.DEVNULL, capture_output=True, timeout=30)
    COMMANDS.append(f"{result.returncode}  [{cwd.relative_to(ROOT).as_posix()}] {shlex.join(argv)}")
    return result


def add(z, path, inputs, opts=(), limits=()):
    for existing in path.parent.glob(path.name + ".[0-9]*"):
        assert existing.is_file()
        existing.unlink()
    path.unlink(missing_ok=True)
    volumes = [f"-v{n}b" for n in limits]
    result = run(z, "a", "-t7z", *MANUAL, *opts, *volumes, path_arg(path), *map(path_arg, inputs))
    assert result.returncode == 0, (path, result.stdout, result.stderr)


def number(data, at):
    first = data[at]
    for extra in range(8):
        if not first & (0x80 >> extra):
            low = int.from_bytes(data[at + 1:at + 1 + extra], "little")
            return (((first & (0x7f >> extra)) << (extra * 8)) | low), at + extra + 1
    return int.from_bytes(data[at + 1:at + 9], "little"), at + 9


def geometry(data, offset=0):
    assert data[offset:offset + 8] == ARCHIVE_START
    start_crc, next_offset, next_size, next_crc = struct.unpack_from("<IQQI", data, offset + 8)
    assert zlib.crc32(data[offset + 12:offset + 32]) == start_crc
    next_start = offset + 32 + next_offset
    end = next_start + next_size
    assert end <= len(data)
    assert zlib.crc32(data[next_start:end]) == next_crc
    result = dict(signature=offset, pack_start=offset + 32, next_start=next_start, next_size=next_size, end=end,
                next_type=data[next_start] if next_size else None, tail=len(data) - end,
                start_crc=f"{start_crc:08x}", next_crc=f"{next_crc:08x}")
    if data[next_start:next_start + 2] == b"\x17\x06":
        pack_pos, at = number(data, next_start + 2)
        amount, at = number(data, at)
        assert data[at] == 9
        at += 1
        sizes = []
        for _ in range(amount):
            size, at = number(data, at)
            sizes.append(size)
        metadata_start = offset + 32 + pack_pos
        assert metadata_start + sum(sizes) == next_start
        result["encoded_metadata"] = dict(start=metadata_start, end=next_start, sizes=sizes)
    return result


def fields(result):
    response = (result.stdout + result.stderr).decode(errors="replace").splitlines()
    qualities = {"Type", "Method", "Solid", "Blocks", "Offset", "Physical Size", "Total Physical Size", "Tail Size",
                 "Headers Size", "Volumes", "SubType", "Characteristics", "Errors", "Warnings"}
    info = [line for line in response if line.split(" = ", 1)[0] in qualities and " = " in line]
    diagnostics = [line for line in response if any(s in line for s in ("ERROR", "Error", "WARN", "Warning",
                                                                       "Unexpected end", "data after"))]
    return dict(exit=result.returncode, facts=info[:40], diagnostics=diagnostics[-12:])


def read_member(z, path, member=SOURCE, original=None, more=()):
    result = run(z, "x", "-so", *more, path_arg(path), member)
    return dict(exit=result.returncode, bytes=len(result.stdout), sha256=sha(result.stdout),
                matches=(result.stdout == original) if original is not None else None,
                diagnostic=[line for line in result.stderr.decode(errors="replace").splitlines() if line.strip()][:10])


def observe(z, path, source=None, more=()):
    listing = fields(run(z, "l", "-slt", *more, path_arg(path)))
    testing = fields(run(z, "t", *more, path_arg(path)))
    extraction = read_member(z, path, original=source, more=more) if source is not None else None
    return dict(list=listing, test=testing, member=extraction)


def marker_archive(z, inputs, label, options):
    path = FIXTURES / f"{label}.7z"
    add(z, path, inputs, options)
    info = geometry(path.read_bytes())
    return path, info


def seeds():
    originals = {
        SOURCE: pseudo("bytes spanning physical volumes", 4096) + b"Archive envelope text.\n" * 24,
        "b-solid-neighbor.bin": b"Archive envelope text.\n" * 63 + pseudo("solid neighbor", 1877),
        "c-empty.bin": b"",
    }
    for i in range(10):
        originals[f"meta-{i:02d}-same-long-shared-stem-{i % 3:02d}.txt"] = (f"entry {i}\n" * (i + 1)).encode()
    paths = [write(FIXTURES / name, data) for name, data in originals.items()]
    # A byte-distinct valid second archive makes candidate selection observable.
    secondary = write(FIXTURES / "backup-input" / SOURCE, b"secondary independent archive\n" * 3)
    return originals, paths, secondary


def native_splits(z, originals, paths):
    variants = [
        ("copy-plain", ("-m0=Copy", "-ms=off", "-mhc=off"), 0x01),
        ("lzma2-nonsolid-plain", ("-m0=LZMA2:d=4k", "-ms=off", "-mhc=off"), 0x01),
        ("lzma2-solid-encoded", ("-m0=LZMA2:d=4k", "-ms=on", "-mhc=on"), 0x17),
        ("lzma-solid-encoded", ("-m0=LZMA:d=4k", "-ms=on", "-mhc=on"), 0x17),
    ]
    report = {}
    unsplit = {}
    for label, options, expected_type in variants:
        base, header = marker_archive(z, paths, label, options)
        raw = base.read_bytes()
        assert header["next_type"] == expected_type
        unsplit[label] = base
        pack_end = header["next_start"]
        end = header["end"]
        # Boundaries inside magic, version, both checksums, both 64-bit
        # fields, packed bytes, encoded header link and final byte.
        cuts = sorted({3, 7, 10, 14, 21, 29, 31, 32, 33, 187, 1200, 2500,
                       pack_end // 2, pack_end - 1, pack_end, pack_end + 1, pack_end + 5, end - 4, end - 1})
        if expected_type == 0x17:
            metadata = header["encoded_metadata"]["start"]
            cuts = sorted(set(cuts + [metadata - 1, metadata, metadata + 1, (metadata + pack_end) // 2]))
        cuts = [x for x in cuts if 0 < x < end]
        lengths = [x - y for y, x in zip([0, *cuts], cuts)]
        native = FIXTURES / "native" / (label + ".7z")
        native.parent.mkdir(exist_ok=True)
        add(z, native, paths, options, [*lengths, 1024])
        parts = sorted(native.parent.glob(native.name + ".[0-9]*"), key=lambda x: int(x.suffix[1:]))
        assert [p.suffix for p in parts] == [f".{i:03d}" for i in range(1, len(parts) + 1)]
        data = b"".join(p.read_bytes() for p in parts)
        assert data == raw, (label, sha(data), sha(raw))
        assert [part.stat().st_size for part in parts] == [*lengths, end - cuts[-1]]
        first = parts[0]
        obs = observe(z, first, source=originals[SOURCE])
        assert obs["test"]["exit"] == 0 and obs["member"]["matches"]
        check = fields(run(z, "t", "-t7z.split", path_arg(first)))
        assert check["exit"] == 0
        direct = fields(run(z, "t", "-t7z", path_arg(first)))
        split_raw = run(z, "x", "-so", "-tsplit", path_arg(first))
        assert split_raw.returncode == 0 and split_raw.stdout == raw
        extracted = {path: read_member(z, first, path, value) for path, value in originals.items()}
        assert all(r["exit"] == 0 and r["matches"] for r in extracted.values())
        report[label] = dict(header=header, sha256=sha(raw), cuts=cuts,
                             volumes=[dict(path=path_arg(part), size=part.stat().st_size, sha256=sha(part.read_bytes())) for part in parts],
                             default=obs, explicit_nested=check, inner_only=direct,
                             split_raw_sha256=sha(split_raw.stdout), extracted=extracted)
    return report, unsplit


def split_observations(z, archive, source):
    raw = archive.read_bytes()
    header = geometry(raw)
    cuts = [37, header["next_start"] - 19, len(raw) - 6]
    n1, n2, n3, n4 = (raw[a:b] for a, b in zip([0, *cuts], [*cuts, len(raw)]))
    mapping = {
        "ordered": [(1, n1), (2, n2), (3, n3), (4, n4)],
        "created-reverse": [(4, n4), (3, n3), (2, n2), (1, n1)],
        "rename-swap-data": [(1, n1), (2, n3), (3, n2), (4, n4)],
        "missing-middle": [(1, n1), (3, n3), (4, n4)],
        "missing-last": [(1, n1), (2, n2), (3, n3)],
        "missing-first": [(2, n2), (3, n3), (4, n4)],
        "gap-after-extent": [(1, raw), (3, b"ignored gap payload")],
        "empty-intermediate-lossless": [(1, n1), (2, b""), (3, n2), (4, n3), (5, n4)],
        "empty-intermediate-missing-data": [(1, n1), (2, b""), (3, n3), (4, n4)],
        "empty-first": [(1, b""), (2, n1), (3, n2), (4, n3), (5, n4)],
        "empty-last": [(1, n1), (2, n2), (3, n3), (4, n4), (5, b"")],
        "contiguous-extra-bytes": [(1, n1), (2, n2), (3, n3), (4, n4), (5, b"outside declared extent")],
        "extra-unused-zero-suffix": [(0, b"zero suffix"), (1, raw)],
        "raw-complete-first-only": [(1, raw)],
        "zero-start-multivolume": [(1, rewrite_start(raw, zero_start=True)[:37]), (2, n2), (3, n3), (4, n4)],
    }
    report = {}
    for label, columns in mapping.items():
        base = FIXTURES / "split-variants" / label / "case.7z"
        parts = {number: write(base.with_suffix(f".7z.{number:03d}"), value) for number, value in columns}
        entered = parts[1] if 1 in parts else parts[2]
        data = b"".join(value for i, value in sorted(columns) if i > 0)
        for i in sorted(parts):
            assert parts[i].parent == base.parent
        details = observe(z, entered, source)
        if label == "ordered":
            details["open-first-as-split"] = fields(run(z, "t", "-t7z.split", path_arg(entered)))
            details["open-second-alone"] = observe(z, parts[2], source)
            details["explicit-reverse-operands"] = fields(run(z, "t", *[path_arg(parts[i]) for i in (4, 3, 2, 1)]))
        raw_split = run(z, "x", "-so", "-tsplit", path_arg(entered))
        details["split-only"] = dict(exit=raw_split.returncode, length=len(raw_split.stdout), sha256=sha(raw_split.stdout),
                                     identical=(raw_split.stdout == raw))
        report[label] = dict(part_lengths={i: len(payload) for i, payload in columns},
                             numeric_concat_sha256=sha(data), numeric_concat_matches=(data == raw), probes=details)
    return report


def rewrite_start(raw, *, next_offset=None, next_crc=None, zero_start=False, corrupt_crc=False):
    if zero_start:
        return raw[:8] + bytes(24) + raw[32:]
    _, off, size, crc = struct.unpack_from("<IQQI", raw, 8)
    desc = struct.pack("<QQI", off if next_offset is None else next_offset, size, crc if next_crc is None else next_crc)
    stamp = zlib.crc32(desc) ^ int(corrupt_crc)
    return raw[:8] + struct.pack("<I", stamp) + desc + raw[32:]


def prefixed(z, base, alternate, originals):
    raw = base.read_bytes()
    alt = alternate.read_bytes()
    primary = originals[SOURCE]
    known_alt = b"secondary independent archive\n" * 3
    prefix = b"inert archive container\n" + pseudo("prefix data only", 77)
    tail = b"inert bytes beyond declared extent\n"
    head = geometry(raw)
    changed_offset = struct.unpack_from("<Q", raw, 12)[0] + len(prefix)
    corrupt_start = rewrite_start(raw, corrupt_crc=True)
    corrupt_next_crc = rewrite_start(raw, next_crc=int(head["next_crc"], 16) ^ 1)
    bad_metadata = bytearray(raw)
    bad_metadata[head["next_start"] + 1] ^= 0x40
    known = [
        ("offset-zero", b"", raw, b"", primary),
        ("plain-inert-prefix", prefix, raw, b"", primary),
        ("one-byte-prefix", b"!", raw, b"", primary),
        ("aligned-prefix", b"x" * 4096, raw, b"", primary),
        ("bare-tail", b"", raw, tail, primary),
        ("prefixed-tail", prefix, raw, tail, primary),
        ("bare-two-valid", b"", raw, alt, primary),
        ("prefixed-two-valid", prefix, raw, alt, primary),
        ("offset-adjusted-incorrectly", prefix, rewrite_start(raw, next_offset=changed_offset), b"", primary),
        ("start-crc-only-invalid", prefix, corrupt_start, b"", primary),
        ("next-crc-only-invalid", prefix, corrupt_next_crc, b"", primary),
        ("next-header-byte-corrupt", prefix, bytes(bad_metadata), b"", primary),
        ("raw-magic-decoy", prefix + MAGIC + b"!" * 30, raw, b"", primary),
        ("bad-start-crc-leading-decoy", prefix + corrupt_start[:32] + b"!" * 9, raw, b"", primary),
        ("bad-start-crc-at-zero-with-second", corrupt_start, alt, b"", known_alt),
        ("bad-next-crc-leading-decoy", prefix + corrupt_next_crc, alt, b"", known_alt),
        ("bad-next-crc-at-zero-with-second", corrupt_next_crc, alt, b"", known_alt),
        ("valid-start-out-of-range-decoy", prefix + rewrite_start(raw, next_offset=(1 << 64) - 1)[:32], alt, b"", known_alt),
        ("zero-start-no-prefix", b"", rewrite_start(raw, zero_start=True), b"", primary),
        ("zero-start-with-prefix", prefix, rewrite_start(raw, zero_start=True), b"", primary),
        ("zero-start-with-trailing", b"", rewrite_start(raw, zero_start=True), tail, primary),
        ("zero-start-leading-decoy", prefix + rewrite_start(raw, zero_start=True)[:32], alt, b"", known_alt),
        ("valid-header-only-at-tail", b"", raw, raw[:32], primary),
        ("missing-end-header", prefix, raw[:head["next_start"]], b"", primary),
    ]
    report = {}
    for label, pre, body, trailer, expect in known:
        path = write(FIXTURES / "prefix" / f"{label}.7z", pre + body + trailer)
        result = observe(z, path, expect, ("-t7z",))
        default = observe(z, path, expect) if label in ("plain-inert-prefix", "prefixed-tail", "raw-magic-decoy",
                                                            "bad-next-crc-at-zero-with-second", "prefixed-two-valid") else None
        result["archive_sha256"] = sha(path.read_bytes())
        result["supplied_offsets"] = [len(pre), len(pre) + len(body)]
        if default is not None:
            result["default"] = default
        if result["member"] is not None:
            result["member"]["is_primary"] = result["member"]["sha256"] == sha(primary)
            result["member"]["is_alt"] = result["member"]["sha256"] == sha(known_alt)
        report[label] = result
    # Harmless executable-shaped header only. It has no PE signature or code.
    stub = b"MZ" + bytes(62) + b"inert\n"
    write(FIXTURES / "prefix" / "inert-stub.bin", stub)
    path = write(FIXTURES / "prefix" / "inert-prepended.sfx.bin", stub + raw)
    report["non-seven-extension"] = dict(default=observe(z, path, primary),
                                         forced=observe(z, path, primary, ("-t7z",)))
    raw_split = stub + raw
    seams = [8, len(stub) + 3, len(stub) + 22, len(stub) + head["next_start"] + 3]
    volume = FIXTURES / "prefix" / "split-case.7z"
    parts = [write(volume.with_suffix(f".7z.{i:03d}"), raw_split[a:b])
             for i, (a, b) in enumerate(zip([0, *seams], [*seams, len(raw_split)]), 1)]
    raw_read = run(z, "x", "-so", "-tsplit", path_arg(parts[0]))
    assert raw_read.returncode == 0 and raw_read.stdout == raw_split
    report["stub-plus-split"] = dict(default=observe(z, parts[0], primary),
                                    nested=observe(z, parts[0], primary, ("-t7z.split",)),
                                    concat_sha256=sha(raw_split), prefix_length=len(stub), cuts=seams)
    return report


def scan_bounds(z, archive):
    raw = archive.read_bytes()
    jobs = [
        ("tiny", (0, 1, 15, 16, 17, 31, 32, 33), ((), ("-t7z",), ("-t*:s0",), ("-t*:s16b",), ("-t7z:s0",), ("-t7z:s16b",))),
        ("eight-mib", tuple(MIB8 + d for d in (-64, -33, -32, -31, -7, -6, -5, -1, 0, 1, 32, 64)),
         ((), ("-t7z",), ("-t*:s8m",), ("-t7z:s8m",), ("-t*:s9m",), ("-t7z:s9m",))),
    ]
    output = {}
    for label, shifts, modes in jobs:
        cases = {}
        for start in shifts:
            path = FIXTURES / "scan" / f"archive-offset-{start}.7z"
            path.parent.mkdir(exist_ok=True)
            with path.open("wb") as stream:
                # Sparse where the filesystem permits it. The skipped bytes
                # are defined zero bytes and the signature never executes.
                stream.seek(start)
                stream.write(raw)
            cases[start] = {shlex.join(mode) or "default": fields(run(z, "t", *mode, path_arg(path))) for mode in modes}
            if label == "eight-mib":
                cases[start]["archive_sha256"] = sha(path.read_bytes())
                path.unlink()
        output[label] = cases
    return output


def recovery_edges(z, sources, originals):
    results = {}
    for label, source in sources.items():
        raw = source.read_bytes()
        info = geometry(raw)
        samples = {
            "zero-at-start": rewrite_start(raw, zero_start=True),
            "zero-and-no-next": rewrite_start(raw, zero_start=True)[:info["next_start"]],
            "zero-plus-suffix": rewrite_start(raw, zero_start=True) + b"tail",
            "bad-start-crc-not-zeroed": rewrite_start(raw, corrupt_crc=True),
        }
        for kind, body in samples.items():
            path = write(FIXTURES / "recovery" / f"{label}-{kind}.7z", body)
            results[f"{label}/{kind}"] = observe(z, path, originals[SOURCE], ("-t7z",))
    empty_start = bytes(20)
    empty = ARCHIVE_START + struct.pack("<I", zlib.crc32(empty_start)) + empty_start
    empty_path = write(FIXTURES / "recovery" / "zero-next-size-correct-start-crc.7z", empty)
    results["empty-with-valid-crc"] = dict(geometry=geometry(empty), result=observe(z, empty_path))
    return results


def independent(tar, originals):
    report = {}
    for name in ("lzma2-solid-encoded.7z", "prefix/plain-inert-prefix.7z", "prefix/inert-prepended.sfx.bin",
                 "prefix/prefixed-tail.7z", "prefix/raw-magic-decoy.7z", "prefix/zero-start-no-prefix.7z",
                 "native/lzma2-solid-encoded.7z.001"):
        path = FIXTURES / name
        if tar.lower().endswith(".exe") and shutil.which("wslpath"):
            archive = subprocess.run(["wslpath", "-w", str(path)], capture_output=True, check=True).stdout.decode().strip()
        else:
            archive = str(path)
        result = run(tar, "-xOf", archive, SOURCE)
        report[name] = dict(exit=result.returncode, bytes=len(result.stdout), match=result.stdout == originals[SOURCE],
                            sha256=sha(result.stdout), stderr=result.stderr.decode(errors="replace").strip())
    return report


def main():
    if not __debug__:
        raise SystemExit("The fixture replay requires validation assertions to be enabled.")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seven", default=shutil.which("7zz"), help="path to the 7-Zip command-line tool")
    parser.add_argument("--tar", help="optional libarchive bsdtar executable")
    args = parser.parse_args()
    if not args.seven:
        parser.error("supply --seven or put 7zz on PATH")
    z = str(Path(args.seven).resolve())
    FIXTURES.mkdir(exist_ok=True)
    print("Independently producing split and unsplit controls", flush=True)
    originals, inputs, second_input = seeds()
    report = {"oracle": run(z, "i").stdout.decode().splitlines()[1]}
    report["native"], unsplit = native_splits(z, originals, inputs)
    chosen = unsplit["lzma2-solid-encoded"]
    report["split_variants"] = split_observations(z, chosen, originals[SOURCE])
    print("Measuring prefix selection and scan boundaries", flush=True)
    alt = FIXTURES / "alternate.7z"
    alt.unlink(missing_ok=True)
    backup = run(z, "a", "-t7z", *MANUAL, "-m0=Copy", "-mhc=off", "../alternate.7z", SOURCE, cwd=second_input.parent)
    assert backup.returncode == 0 and read_member(z, alt, original=second_input.read_bytes())["matches"]
    report["prefix_variants"] = prefixed(z, chosen, alt, originals)
    report["recovery"] = recovery_edges(z, unsplit, originals)
    report["scan_bounds"] = scan_bounds(z, chosen)
    if args.tar:
        tar = str(Path(args.tar).resolve())
        report["independent"] = dict(version=run(tar, "--version").stdout.decode(errors="replace").strip(),
                                     cases=independent(tar, originals))
    (ROOT / "observations.json").write_text(json.dumps(report, indent=2) + "\n")
    (ROOT / "commands.txt").write_text("\n".join(COMMANDS) + "\n")
    (ROOT / "sha256.txt").write_text("".join(f"{sha(p.read_bytes())}  fixtures/{path_arg(p)}\n" for p in sorted(FIXTURES.rglob("*")) if p.is_file()))
    print(f"Recorded {len(COMMANDS)} black-box commands.", flush=True)


if __name__ == "__main__":
    main()
