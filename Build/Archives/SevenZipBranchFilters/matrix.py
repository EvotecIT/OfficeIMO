"""Run black-box transform matrices. The rows are synthetic instruction data."""
import argparse
import collections
import itertools
import json
import lzma
import random
import struct
from pathlib import Path

import probe as p


def check_streamed(xz, encoded, original):
    assert p.run([xz, "-dc"], encoded, log=False).stdout == original
    for in_step, out_step in ((1, 1), (2, 5), (3, 2), (7, 17), (31, 4), (257, 31)):
        decoder = lzma.LZMADecompressor()
        result = bytearray()
        for i in range(0, len(encoded), in_step):
            result.extend(decoder.decompress(encoded[i:i + in_step], max_length=out_step))
            while not decoder.eof and not decoder.needs_input:
                result.extend(decoder.decompress(b"", max_length=out_step))
        assert decoder.eof and not decoder.unused_data and result == original


def xz_case_matrix(xz, kind, cases, start=0, step=16):
    data = b"".join(row for _, row in cases)
    assert all(len(row) == step for _, row in cases)
    encoded = p.xz_encoded(xz, kind, data, start, f"--block-size={step}")
    blocks = p.xz_blocks(encoded)
    assert len(blocks) == len(cases)
    check_streamed(xz, encoded, data)
    return {name: (source, block["intermediate"]) for (name, source), block in zip(cases, blocks, strict=True)}


def verify_same_7z(z, xz, kind, cases, start=0):
    method, mid, _, _ = p.LAYOUT[kind]
    data = b"".join(row for _, row in cases)
    scratch_base = f"matrix-{kind}-work"
    path = p.write(f"{scratch_base}.bin", data)
    native = p.add(z, f"{scratch_base}.7z", [f"-m0={method}:{start}" if start else f"-m0={method}", "-m1=Copy"], [path.name])
    p.assert_7z(z, native, {path.name: data})
    info = p.inspect(native.read_bytes())
    folder, = info["folder_details"]
    assert folder["coders"][1]["method"] == mid
    native_wire, = info["packed"]
    xblock, = p.xz_blocks(p.xz_encoded(xz, kind, data, start))
    assert xblock["intermediate"] == native_wire
    observation = dict(bytes=len(data), original_sha256=p.sha(data), intermediate_sha256=p.sha(native_wire),
                       seven_zip_sha256=p.sha(native.read_bytes()), cases=len(cases))
    native.unlink()
    path.unlink()
    return observation


def keep_example(cases, selected):
    return [{"case": k, "plain": cases[k][0].hex(), "filtered": cases[k][1].hex()} for k in selected]


def x86_cases(z, xz):
    cases = []
    isolated = []
    for opcode, high, low in itertools.product((0xe8, 0xe9), range(256), (0, 3, 0x7ffffc, 0xfffffc, 0xffffff)):
        key = f"{opcode:02x}/{high:02x}/{low:06x}"
        # Index 3, so isolated relative PC is 8.
        op = (high << 24) | low
        case = b"\x90" * 3 + bytes([opcode]) + op.to_bytes(4, "little") + b"\x90" * 8
        cases.append((key, case))
        isolated.append((key, opcode, high, op))
    overlaps = []
    # Prefix a candidate outside the isolated range, potentially altering the
    # status of a second candidate even though the first didn't change.
    for delta, first, second, fill, high in itertools.product(range(1, 6), (0xe8, 0xe9, 0x90),
                                                              (0xe8, 0xe9), (0, 0xff, 0x7f, 0x80, 0x11),
                                                              (0, 0xff, 0x7f)):
        data = bytearray(b"\x90" * 16)
        data[:delta + 5] = bytes([fill]) * (delta + 5)
        data[0] = first
        data[delta] = second
        data[delta + 4] = high
        key = f"overlap/{delta}/{first:02x}/{second:02x}/{fill:02x}/{high:02x}"
        overlaps.append((key, delta, first, second, fill, high))
        cases.append((key, bytes(data)))
    for amount in range(1, 6):
        cases.append((f"tail/{amount}", b"\x90" * (16 - amount) + b"\xe8" + b"\x00" * (amount - 1)))
    observed = xz_case_matrix(xz, "x86", cases)
    for key, opcode, high, imm in isolated:
        plain, wire = observed[key]
        if high in (0x00, 0xff):
            normalized = (imm + 8) & 0x1ffffff
            if normalized & 0x1000000:
                normalized |= 0xfe000000
            expected = plain[:4] + normalized.to_bytes(4, "little") + plain[8:]
            assert expected == wire, (key, plain.hex(), wire.hex(), expected.hex())
        else:
            assert wire == plain, (key, plain.hex(), wire.hex())
    for amount in range(1, 5):
        row = observed[f"tail/{amount}"]
        assert row[0] == row[1]
    row = observed["tail/5"]
    assert row[0] != row[1]
    exceptions = []
    for key, delta, first, second, fill, high in overlaps:
        if first == 0x90 or high not in (0, 0xff):
            continue
        plain, wire = observed[key]
        if plain[4] in (0, 0xff):
            continue
        without_first = observed[f"overlap/{delta}/90/{second:02x}/{fill:02x}/{high:02x}"]
        if wire[delta + 1:] != without_first[1][delta + 1:]:
            exceptions.append(key)
    selected = ["e8/00/fffffc", "e9/ff/000003", "e8/01/000003", "e9/80/000003", "tail/4", "tail/5"]
    selected += [next(key for key in exceptions if key.startswith(f"overlap/{delta}/")) for delta in sorted({int(k.split("/")[1]) for k in exceptions})]
    selected += [key.replace(key.split("/")[2], "90", 1) for key in selected if key.startswith("overlap/")]
    return dict(row_matrix_7z_and_xz_same=verify_same_7z(z, xz, "x86", cases),
                isolated_cases=len(isolated), overlapping_cases=len(overlaps), history_examples_count=len(exceptions),
                examples=keep_example(observed, selected),
                overlap_exceptions=keep_example(observed, exceptions), history=history(z, xz))


def history(z, xz):
    rng = random.Random(5273)
    choices = (0, 0, 255, 255, 0x7f, 0x80, 0xe8, 0xe9, 0x90)
    pairs = []
    for _ in range(5000):
        distance = rng.randrange(1, 5)
        row = bytearray(rng.choices(choices, k=10)) + b"\x90" * 6
        row[0], row[distance], row[distance + 4] = 0xe8, 0xe9, rng.choice((0, 255))
        if row[4] in (0, 255):
            row[4] = 0x7f
        pairs.append(bytes(row))
    cases = []
    for i, row in enumerate(pairs):
        cases.extend([(f"{i}a", row), (f"{i}b", b"\x90" + row[1:])])
    samples = {}
    for start in (0, 0x100, 0x10000, 0x800000, 0x1000000, 0x00ffffff, 0xfffffff0):
        measured = xz_case_matrix(xz, "x86", cases, start)
        affected = [i for i in range(len(pairs)) if measured[f"{i}a"][1][1:] != measured[f"{i}b"][1][1:]]
        assert affected
        samples[str(start)] = dict(pairs_with_later_byte_difference=len(affected),
                                   examples=keep_example(measured, [f"{i}{suffix}" for i in affected[:5] for suffix in "ab"]))
    inputs = []
    for i in (7, 18, 25):
        row = pairs[i]
        inputs.extend([(f"{i}a", row), (f"{i}b", b"\x90" + row[1:])])
    data = b"".join(row for _, row in inputs)
    source = p.write("x86-overlap.bin", data)
    archive = p.add(z, "x86-overlap-copy.7z", ["-m0=BCJ", "-m1=Copy"], [source.name])
    p.assert_7z(z, archive, {source.name: data})
    wire, = p.inspect(archive.read_bytes())["packed"]
    xz_archive = p.write("x86-overlap.xz", p.xz_encoded(xz, "x86", data))
    assert p.xz_blocks(xz_archive.read_bytes())[0]["intermediate"] == wire
    assert wire != data
    samples["retained_7z"] = p.add_observation(archive)
    return samples


def arm_cases(z, xz):
    cases = []
    for top, immediate in itertools.product(range(256), (0, 1, 0x7fffff, 0x800000, 0xfffffe, 0xffffff)):
        key = f"{top:02x}/{immediate:06x}"
        cases.append((key, p.words(0xe1a00000, (top << 24) | immediate, 0xe1a00000)))
    matrices = {}
    for start in (0, 4, 0xfffffffc):
        result = xz_case_matrix(xz, "arm", cases, start, step=12)
        for key, original in cases:
            top, imm = [int(s, 16) for s in key.split("/")]
            expected = p.words(0xe1a00000, (top << 24) | ((imm + ((start + 12) >> 2)) & 0xffffff), 0xe1a00000) if top == 0xeb else original
            assert result[key][1] == expected, (key, start, result[key][1].hex(), expected.hex())
        matrices[str(start)] = keep_example(result, ["eb/ffffff", "eb/7fffff", "ea/000001", "1b/000001", "fa/000001"])
    return dict(row_matrix_7z_and_xz_same=verify_same_7z(z, xz, "arm", cases), cases=len(cases), examples=matrices)


def arm64_page_immediate(immediate, start):
    page = ((start + 4) & 0xffffffff) >> 12
    reduced = (immediate + page) & 0x3ffff
    return (reduced ^ 0x20000) - 0x20000 if -0x20000 <= immediate < 0x20000 else immediate


def arm64_cases(z, xz):
    cases = []
    for top, immediate in itertools.product(range(64), (0, 1, 0x1ffffff, 0x2000000, 0x3fffffe, 0x3ffffff)):
        cases.append((f"branch/{top:02x}/{immediate:07x}", p.words(0xd503201f, (top << 26) | immediate, 0xd503201f)))
    # Probe every immediate bit and signed extrema around powers of two.
    immediates = {0, 1, -1}
    for power in range(1, 21):
        for delta in range(-2, 3):
            for sign in (-1, 1):
                signed = sign * ((1 << power) + delta)
                if -0x100000 <= signed < 0x100000:
                    immediates.add(signed)
    adrp_cases = []
    for imm in sorted(immediates):
        for reg in (0, 1, 19, 31):
            key = f"page/{imm}/{reg}"
            case = p.words(0xd503201f, p.adrp(imm, reg), 0xd503201f)
            adrp_cases.append((key, case))
    cases += adrp_cases
    reports = {}
    for start in (0x1000, 0xffc, 0xffffeffc, 0xfffffffc):
        result = xz_case_matrix(xz, "arm64", cases, start, step=12)
        for key, original in cases:
            if key.startswith("branch/"):
                _, top, imm = key.split("/")
                top, imm = int(top, 16), int(imm, 16)
                word = (top << 26) | imm
                if top == 0x25:
                    word = (top << 26) | ((imm + ((start + 4) >> 2)) & 0x3ffffff)
                elif word & 0x9f000000 == 0x90000000:
                    encoded = ((word >> 29) & 3) | (((word >> 5) & 0x7ffff) << 2)
                    immediate = (encoded ^ 0x100000) - 0x100000
                    word = p.adrp(arm64_page_immediate(immediate, start), word & 31)
                expected = p.words(0xd503201f, word, 0xd503201f)
                assert result[key][1] == expected, (key, start, result[key][1].hex(), expected.hex())
        pages = []
        for key, original in adrp_cases:
            _, imm, reg = key.split("/")
            imm, reg = int(imm), int(reg)
            word, = struct.unpack_from("<I", result[key][1], 4)
            raw_imm = ((word >> 29) & 3) | (((word >> 5) & 0x7ffff) << 2)
            observed_imm = (raw_imm ^ 0x100000) - 0x100000
            assert word == p.adrp(observed_imm, reg)
            expected_imm = arm64_page_immediate(imm, start)
            assert observed_imm == expected_imm, (imm, start, observed_imm, expected_imm)
            pages.append((imm, reg, observed_imm))
        reports[str(start)] = dict(cases=len(pages), changed=sum(source != wire for source, _, wire in pages),
            examples=keep_example(result, ["branch/25/0000000", "branch/25/3ffffff", "branch/05/0000001", "page/-1/19", "page/0/31", "page/1/1", "page/-131073/1", "page/-131072/1", "page/131071/1", "page/131072/1"]))
    return dict(row_matrix_7z_and_xz_same=verify_same_7z(z, xz, "arm64", cases, 0xffc),
                cases=len(cases), page_report=reports)


def native_auto(z):
    # PE-shaped, deliberately missing Executable Image flag, an entry point
    # and any executable section. This file is inert data, with a .bin suffix.
    data = bytearray(1024)
    data[:2] = b"MZ"
    struct.pack_into("<I", data, 0x3c, 0x80)
    data[0x80:0x84] = b"PE\0\0"
    struct.pack_into("<HHIIIHH", data, 0x84, 0x14c, 1, 0, 0, 0, 224, 0x100)
    opt = 0x98
    struct.pack_into("<H", data, opt, 0x10b)
    struct.pack_into("<I", data, opt + 8, 512)
    struct.pack_into("<I", data, opt + 24, 0x1000)
    struct.pack_into("<III", data, opt + 28, 0x400000, 0x1000, 0x200)
    struct.pack_into("<II", data, opt + 56, 0x2000, 0x200)
    struct.pack_into("<H", data, opt + 68, 3)
    struct.pack_into("<I", data, opt + 92, 16)
    struct.pack_into("<8sIIIIIIHHI", data, opt + 224, b".data\0\0\0", 512, 0x1000, 512, 512, 0, 0, 0, 0, 0x40000040)
    pattern = bytes.fromhex(p.SAMPLES["x86"])
    data[512:512 + len(pattern)] = pattern
    source = p.write("inert-pe-header.bin", data)
    report = {}
    for label, opts, methods in (
        ("analyze-5", ["-mx=5"], ["21"]),
        ("analyze-9-level-5", ["-myx=9", "-mx=5"], ["21", "03030103"]),
        ("analyze-9-level-9", ["-myx=9", "-mx=9"], ["030101", "030101", "21", "0303011b"]),
    ):
        archive = p.add(z, f"inert-pe-{label}.7z", opts, [source.name])
        p.assert_7z(z, archive, {source.name: bytes(data)})
        info = p.inspect(archive.read_bytes())
        folder, = info["folder_details"]
        assert [c["method"] for c in folder["coders"]] == methods
        observation = p.add_observation(archive)
        if methods[0] == "21":
            intermediate = p.raw_lzma2(info["packed"][0], int(folder["coders"][0]["properties"], 16))
            if len(methods) > 1:
                assert intermediate != data
                assert intermediate[512:523] == bytes.fromhex("90 e8 0a 02 00 00 e9 06 02 00 00")
            else:
                assert intermediate == data
            observation["intermediate_sha256"] = p.sha(intermediate)
        report[label] = observation
    return report


def existing_fixture_inputs(root):
    fixture_root = root.resolve() / "Sources" / "OfficeIMO.Archives.Tests" / "Fixtures"
    seven_zip_dir = fixture_root / "IndependentSevenZip"
    xz_dir = fixture_root / "IndependentXzLzip"
    text_x86 = xz_dir / "text-x86.xz"
    required = [seven_zip_dir / "manifest.json", xz_dir / "manifest.json", text_x86]
    missing = [file for file in required if not file.is_file()]
    if missing:
        raise FileNotFoundError("Missing comparison inputs: " + ", ".join(map(str, missing)))

    def files_in(directory, suffix):
        manifest = directory / "manifest.json"
        fixtures = json.loads(manifest.read_text(encoding="utf-8"))["fixtures"]
        files = sorted(directory / item["file"] for item in fixtures if item["file"].endswith(suffix))
        if not files:
            raise ValueError(f"No {suffix} comparison fixtures declared in {manifest}")
        return files

    seven_zip_files = files_in(seven_zip_dir, ".7z")
    xz_files = files_in(xz_dir, ".xz")
    if text_x86 not in xz_files:
        raise ValueError(f"Missing comparison declaration for {text_x86}")
    missing = [file for file in seven_zip_files + xz_files if not file.is_file()]
    if missing:
        raise FileNotFoundError("Missing comparison fixtures: " + ", ".join(map(str, missing)))
    return seven_zip_files, xz_files


def staged_existing(z, xz, seven_zip_files, xz_files):
    report = {}
    for file in seven_zip_files:
        result = p.run([z, "l", "-slt", "-pfixture", str(file)])
        methods = sorted({line.split(" = ", 1)[1] for line in result.stdout.decode().splitlines() if line.startswith("Method = ")})
        report[file.name] = dict(sha256=p.sha(file.read_bytes()), methods=methods)
    for file in xz_files:
        result = p.run([xz, "--robot", "--list", "-vv", str(file)])
        rows = [line.split("\t") for line in result.stdout.decode().splitlines() if line.startswith("block\t")]
        filters = sorted({r[-1] for r in rows})
        report[file.name] = dict(filters=filters)
        if file.name == "text-x86.xz":
            original = p.run([xz, "-dc", str(file)]).stdout
            intermediate, = p.xz_blocks(file.read_bytes())
            assert intermediate["filters"][0] == ("04", "")
            diff_count = sum(left != right for left, right in zip(original, intermediate["intermediate"], strict=True))
            report[file.name].update(sha256=p.sha(file.read_bytes()), changed_bytes=diff_count,
                                     original_sha256=p.sha(original), intermediate_sha256=p.sha(intermediate["intermediate"]))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--seven", default=p.Z_DEFAULT)
    parser.add_argument("--xz", default="xz")
    parser.add_argument("--repo", type=Path, required=True, help="Path to an OfficeIMO checkout for existing-fixture comparisons")
    args = parser.parse_args()
    z, xz = args.seven, args.xz
    fixture_inputs = existing_fixture_inputs(args.repo)
    report = {"x86": x86_cases(z, xz), "arm": arm_cases(z, xz), "arm64": arm64_cases(z, xz),
              "auto_detection": native_auto(z), "existing_fixtures": staged_existing(z, xz, *fixture_inputs)}
    (p.ROOT / "matrix-observations.json").write_text(json.dumps(report, indent=2) + "\n")
    (p.ROOT / "matrix-commands.txt").write_text("\n".join(p.COMMANDS) + "\n")
    (p.ROOT / "sha256.txt").write_text("".join(f"{p.sha(file.read_bytes())}  fixtures/{file.name}\n" for file in sorted(p.FIXTURES.iterdir()) if file.is_file()))
    print("Black-box matrix completed.")


if __name__ == "__main__":
    main()
