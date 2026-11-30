"""Generate the RAR5 research evidence and run the installed CLI oracles."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import struct
import subprocess
import tempfile

from wire_fixture_format import first_token, parse_outer, read_block_envelopes, sha, wrap
from wire_vectors import collect_observations, manual_vectors

VERSION = 1
SCRIPT_NAMES = ("generate_fixtures.py", "wire_fixture_format.py", "wire_vectors.py")
ROOT = Path(__file__).resolve().parent


def producer_cases():
    prefixes = (b"The location reference for pan 123 repeats with punctuation.\n", b"Different sentence with tab\tand a second occurrence.\n")
    mixed = bytearray()
    for page in range(16384):
        entropy = hashlib.sha256(struct.pack("<I", page)).digest()
        mixed += entropy + prefixes[page % len(prefixes)] + entropy[:17]
    mixed = bytes(mixed)
    for method in range(1, 6):
        yield f"producer-m{method}", mixed, method, []

    # An inert three-channel ramp and a non-executable series of x86 opcode
    # bytes; the command requests those filters but the produced stream is
    # evidence of filter use only if a descriptor can be identified separately.
    delta = bytes((sample * slope + intercept) % 256
                  for sample in range(8192) for slope, intercept in [(1, 5), (7, 45), (13, 129)])
    yield "producer-delta-blake2sp", delta, 5, ["-mc3d+", "-htb"]

    x86 = bytearray()
    for sample in range(8192):
        x86 += b"synthetic:\x90" + bytes([0xE8 if sample % 3 else 0xE9])
        x86 += struct.pack("<I", 135000 - len(x86))
    yield "producer-x86", bytes(x86), 5, ["-mce+"]


def generate_producer(oracle, out, observe):
    rows = []
    with tempfile.TemporaryDirectory(prefix="producer-", dir=out) as temporary:
        work = Path(temporary)
        source = work / "payload.bin"
        dictionary_kib = 128
        for name, expected, method, filter_options in producer_cases():
            source.write_bytes(expected)
            os.utime(source, (946684800, 946684800))
            options = ["a", "-cfg-", "-ma5", f"-md{dictionary_kib}k", "-s-", "-qo-", "-idq",
                       "-tsm-", "-mc-", f"-m{method}", *filter_options]
            stage = work / f"{name}.rar"
            subprocess.run([str(oracle), *options, stage.name, source.name], check=True, cwd=work, timeout=60)
            body = stage.read_bytes()
            props = parse_outer(body)
            if (props["version"] != 0 or props["solid"] or props["split"] or props["encrypted"]
                    or not props["known_size"] or props["method"] != method
                    or props["dictionary_bytes"] != dictionary_kib * 1024):
                raise ValueError(f"{name} did not emit RAR5 method {method} with a {dictionary_kib} KiB dictionary: {props}")
            payload = body[props["data_offset"]:props["data_offset"] + props["packed_size"]]
            trace = read_block_envelopes(payload)
            prefix = first_token(payload, trace[0])
            trace[0]["first_token"] = prefix
            expected_filter = {"producer-delta-blake2sp": 0, "producer-x86": 1}.get(name)
            if expected_filter is not None and prefix.get("filter", {}).get("kind") != expected_filter:
                raise ValueError(f"Expected producer filter was not observed: {name} {prefix}")
            if name == "producer-delta-blake2sp" and not props["extra_hex"].startswith("220200"):
                raise ValueError("Expected BLAKE2sp extra field")
            rows.append(write_row(out, name, body, payload, expected, trace, observe, props, options, retain_plain=False))
    return rows


def write_row(out, name, body, payload, expected, traces, observe, props, options,
              *, retain_plain=True):
    final = out / f"{name}.rar"
    final.write_bytes(body)
    expected_name = None
    if retain_plain:
        expected_name = name + ".expected"
        (out / expected_name).write_bytes(expected)
    result = observe(final)
    verified = (result["test_exit"] == result["extract_exit"] == 0
                and result["extract_sha256"] == sha(expected))
    print(f"{name:34} {'matched' if verified else 'differed'} ({result['test_exit']}/{result['extract_exit']})",
          flush=True)
    return {
        "name": name, "fixture": final.name, "expected": expected_name,
        "fixture_sha256": sha(body), "expected_size": len(expected),
        "expected_sha256": sha(expected), "payload_sha256": sha(payload),
        "outer_header": props, "oracle": result, "oracle_matched_expectation": verified,
        "producer_arguments": options, "blocks": traces,
        "second_oracle_matches": result["bsdtar_exit"] == 0 and result["bsdtar_extract_sha256"] == sha(expected) if "bsdtar_exit" in result else None,
    }




def capture_digest(command, scratch):
    """Hash oracle output without retaining a large expected or actual plaintext file."""
    with tempfile.TemporaryFile(dir=scratch) as output:
        process = subprocess.run(command, stdout=output, stderr=subprocess.PIPE, timeout=45)
        output.seek(0)
        digest = hashlib.sha256()
        size = 0
        for chunk in iter(lambda: output.read(1024 * 1024), b""):
            size += len(chunk)
            digest.update(chunk)
    return process, size, digest.hexdigest()



def oracle_check(oracle, archive):
    verify = subprocess.run([str(oracle), "t", "-cfg-", "-p-", str(archive)], capture_output=True, timeout=30)
    extract, size, digest = capture_digest([str(oracle), "p", "-cfg-", "-inul", "-p-", str(archive)], archive.parent)
    return {
        "test_exit": verify.returncode,
        "test_tail": verify.stdout.decode(errors="replace").splitlines()[-3:],
        "extract_exit": extract.returncode,
        "extract_size": size,
        "extract_sha256": digest,
    }



def generate(oracle, tar, out):
    out.mkdir(parents=True)

    def observe(archive):
        probe = oracle_check(oracle, archive)
        if tar:
            file_arg = str(archive)
            if tar.suffix.lower() == ".exe" and os.name != "nt":
                file_arg = subprocess.check_output(["wslpath", "-w", file_arg], text=True).strip()
            check, size, digest = capture_digest([str(tar), "-xOf", file_arg], archive.parent)
            probe.update({"bsdtar_exit": check.returncode, "bsdtar_extract_size": size,
                          "bsdtar_extract_sha256": digest,
                          "bsdtar_error": check.stderr.decode(errors="replace").strip()})
        return probe

    members = []
    for name, blocks, expected, options in manual_vectors():
        payload = b"".join(wire for wire, _ in blocks)
        body = wrap(payload, expected, **options)
        traces = [trace for _, trace in blocks]
        members.append(write_row(out, name, body, payload, expected, traces, observe, parse_outer(body), None,
                                 retain_plain=len(expected) <= 64 * 1024))

    negatives = []
    for name, payload, expected, options, traces in collect_observations():
        body = wrap(payload, expected, **options)
        name = "observe-" + name
        negatives.append(write_row(out, name, body, payload, expected, traces, observe, parse_outer(body), None))

    producer = generate_producer(oracle, out, observe)
    return members, negatives, producer


def version(executable, switch):
    call = subprocess.run([str(executable), switch], capture_output=True, text=True, timeout=10)
    return next(line.replace("\r", "") for line in call.stdout.splitlines() if line.strip())


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--rar", type=Path, required=True)
    parser.add_argument("--bsdtar", type=Path)
    parser.add_argument("--out", type=Path, default=ROOT / "fixtures")
    args = parser.parse_args()
    oracle = args.rar.resolve(strict=True)
    tar = args.bsdtar.resolve(strict=True) if args.bsdtar else None
    out = args.out.resolve()
    fixtures, observations, producer = generate(oracle, tar, out)
    manifest = {
        "evidence_schema": VERSION,
        "scripts_sha256": {name: sha((ROOT / name).read_bytes()) for name in SCRIPT_NAMES},
        "oracle": {"version": version(oracle, "-?"), "sha256": sha(oracle.read_bytes())},
        "second_oracle": {"version": version(tar, "--version"), "sha256": sha(tar.read_bytes())} if tar else None,
        "vectors": fixtures, "observations": observations, "producer": producer,
    }
    (out / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    return 0 if all(member["oracle_matched_expectation"] and member["second_oracle_matches"] is not False
                    for member in fixtures + producer) else 1


if __name__ == "__main__":
    raise SystemExit(main())
