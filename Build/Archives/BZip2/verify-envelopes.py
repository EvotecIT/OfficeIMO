"""Differential checks for complete member boundaries in bzip2 containers."""
from argparse import ArgumentParser
import bz2
from hashlib import sha256
from pathlib import Path
import runpy
import subprocess
import zipfile

ROOT = Path(__file__).resolve().parent
FIXTURES = ROOT / "fixtures"
ENVELOPES = ROOT / "envelopes"
CONSTRUCTORS = runpy.run_path(str(ROOT / "verify-fixtures.py"))


def probe_member(input_bytes, size):
    decoder = bz2.BZ2Decompressor()
    pieces = []
    position = 0
    while not decoder.eof:
        if decoder.needs_input:
            take = input_bytes[position:position + size]
            if not take:
                raise EOFError("The first member never reached its footer.")
            position += len(take)
        else:
            take = b""
        pieces.append(decoder.decompress(take, max_length=7))
    return b"".join(pieces), decoder.unused_data + input_bytes[position:]


def seven(path, name, executable):
    result = subprocess.run([executable, "x", "-so", path.name, name], capture_output=True,
                            timeout=30, cwd=path.parent, check=False)
    return result.returncode, result.stdout


def check_standalone(executable):
    positive = [
        "hand-banana.bz2", "mixed-level-concat.bz2", "reference-multiblock.bz2", "rle1-max-bzh1.bz2",
        "selector-extra-32767.bz2", "huff-width20.bz2", "huff-incomplete.bz2",
        "map-unused-symbol.bz2", "legacy-randomized.bz2", "hand-profile-noisy.bz2",
    ]
    tolerated_difference = ["nonzero-padding.bz2", "nonzero-padding-concat.bz2"]
    lines = ["file\t7-Zip standalone exit\texact output bytes\tsha256"]
    for name in positive + tolerated_difference:
        expected = bz2.decompress((FIXTURES / name).read_bytes())
        result = subprocess.run([executable, "x", "-so", "-tbzip2", name], capture_output=True,
                                timeout=30, cwd=FIXTURES, check=False)
        assert result.stdout == expected, name
        if name in positive:
            assert result.returncode == 0, name
        lines.append(f"{name}\t{result.returncode}\t{len(result.stdout)}\t{sha256(result.stdout).hexdigest()}")
    (ROOT / "7z-standalone-oracles.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8")


def check_token_edges(executable):
    build_block = CONSTRUCTORS["fixture_block"]
    make_member = CONSTRUCTORS["member"]
    crc = CONSTRUCTORS["crc"]
    as_bits = CONSTRUCTORS["bits"]
    single_byte = CONSTRUCTORS["for_raw"](b"A")
    extra_empty_band = (single_byte[:105] + as_bits(int(single_byte[105:121], 2) | 0x8000, 16)
                        + "0" * 16 + single_byte[121:])
    over_cap_plain = b"AB" * 50000 + b"C"
    over_cap_column = b"C" + b"B" * 49999 + b"A" * 50000 + b"B"
    over_cap = build_block(over_cap_column, 0, crc(over_cap_plain))
    for seed in range(1000):
        test = bytes(value % 9 for counter in range(5) for value in sha256(bytes([seed % 256, seed // 256, counter])).digest())
        column, primary = CONSTRUCTORS["last_column"](CONSTRUCTORS["rle1"](test))
        stack = sorted(set(column))
        emitted = CONSTRUCTORS["tokens"](column, stack)
        if emitted[49] < 2 and emitted[50] < 2:
            break
    else:
        raise AssertionError("No deterministic run crossed a 50-token boundary.")
    table_sizes = len(stack) + 2
    short_by_id = CONSTRUCTORS["balanced"](range(table_sizes))
    short_by_reverse = CONSTRUCTORS["balanced"](reversed(range(table_sizes)))
    selectors = [index % 2 for index in range((len(emitted) + 49) // 50)]
    cross = build_block(column, primary, crc(test), trees=[short_by_id, short_by_reverse], selectors=selectors)
    widest_selectors = [5, 4, 3, 2, 1, 0]
    all_symbols = bytes(range(256))
    six_trees = [CONSTRUCTORS["balanced"]((index + offset) % 258 for index in range(258)) for offset in range(6)]
    six = CONSTRUCTORS["for_raw"](all_symbols, trees=six_trees, selectors=widest_selectors)
    rows = ["file\tCPython bz2\t7-Zip standalone exit\tbytes emitted"]
    for name, encoded, raw in (
        ("symmap-empty-group.bz2", extra_empty_band, b"A"),
        ("bwt-cap-first-overflow.bz2", over_cap, None),
        ("zle-over-selector-change.bz2", cross, test),
        ("selector-six-trees.bz2", six, all_symbols),
    ):
        wire = make_member([encoded])
        (ENVELOPES / name).write_bytes(wire)
        try:
            observed = bz2.decompress(wire)
        except OSError:
            observed = None
        assert observed == raw, name
        result = subprocess.run([executable, "x", "-so", "-tbzip2", name], capture_output=True,
                                timeout=30, cwd=ENVELOPES, check=False)
        if raw is not None:
            assert (result.returncode, result.stdout) == (0, raw), name
        else:
            assert result.returncode != 0, name
        rows.append(f"{name}\t{'error' if observed is None else 'exact payload'}\t"
                    f"{result.returncode}\t{len(result.stdout)}")
    (ROOT / "token-edge-oracles.tsv").write_text("\n".join(rows) + "\n", encoding="utf-8")


def main():
    parser = ArgumentParser()
    parser.add_argument("--seven-zip", required=True)
    parser.add_argument("--gnu-tar", required=True)
    cli = parser.parse_args()
    ENVELOPES.mkdir(exist_ok=True)
    check_standalone(cli.seven_zip)
    check_token_edges(cli.seven_zip)
    payload = (FIXTURES / "payload.bin").read_bytes()
    member = (FIXTURES / "reference-payload.bz2").read_bytes()
    empty = (FIXTURES / "reference-empty.bz2").read_bytes()
    later = (FIXTURES / "reference-level9.bz2").read_bytes()
    for chunk in (1, 2, 3, 5, 37, 100000):
        for remainder in (b"", b"\x00", b"JUNK", b"BZh", empty + later):
            assert probe_member(member + remainder, chunk) == (payload, remainder)
        try:
            probe_member(member[:-1], chunk)
        except EOFError:
            pass
        else:
            raise AssertionError(f"Truncated footer was accepted with input chunks of {chunk}.")
    rows = ["case\tbzip2 strict scope\tCPython ZIP read\t7-Zip ZIP read\t7-Zip 7z read"]
    for title, extent, expected in (
        ("complete-exact", member, "accept"),
        ("trailing-junk", member + b"JUNK", "invalid"),
        ("trailing-zero", member + b"\x00", "invalid"),
        ("valid-second-empty", member + empty, "invalid"),
        ("second-valid-nonempty", member + later, "invalid"),
        ("truncated-first", member[:-1], "invalid"),
    ):
        zip_path = ENVELOPES / (title + ".zip")
        zip_path.write_bytes(CONSTRUCTORS["make_zip"](extent, payload))
        path_7z = ENVELOPES / (title + ".7z")
        path_7z.write_bytes(CONSTRUCTORS["make_7z"](extent, payload))
        try:
            with zipfile.ZipFile(zip_path) as archive:
                outcome = "exact payload" if archive.read("payload.bin") == payload else "different payload"
        except (OSError, EOFError, zipfile.BadZipFile):
            outcome = "error"
        zip_code, zip_data = seven(zip_path, "payload.bin", cli.seven_zip)
        seven_code, seven_data = seven(path_7z, "payload.bin", cli.seven_zip)
        row = (title, expected, outcome, f"exit={zip_code} output={len(zip_data)}",
               f"exit={seven_code} output={len(seven_data)}")
        rows.append("\t".join(row))
        if expected == "accept":
            assert outcome == "exact payload"
            assert (zip_code, zip_data) == (0, payload)
            assert (seven_code, seven_data) == (0, payload)
    property_path = ENVELOPES / "empty-property-field.7z"
    property_path.write_bytes(CONSTRUCTORS["make_7z"](member, payload, b""))
    property_code, property_data = seven(property_path, "payload.bin", cli.seven_zip)
    assert (property_code, property_data) == (0, payload)
    rows.append("empty-property-field\topen\t-\t-\texit=0, exact bytes")

    source_tar = (FIXTURES / "hand-profile.tar.bz2").read_bytes()
    footer_start = CONSTRUCTORS["bit_image"](source_tar).rfind(CONSTRUCTORS["END"])
    assert footer_start >= 32
    invalid_tar = bytearray(source_tar)
    offset = footer_start + 48
    invalid_tar[offset // 8] ^= 0x80 >> (offset % 8)
    path_tar = ENVELOPES / "bad-footer.tar.bz2"
    path_tar.write_bytes(invalid_tar)
    for tool, args in (
        (cli.gnu_tar, ["-xjOf"]),
        ("C:/Windows/System32/tar.exe", ["-xOf"]),
    ):
        outcome = subprocess.run([tool, *args, path_tar.name, "payload.bin"], capture_output=True,
                                 timeout=30, cwd=ENVELOPES, check=False)
        rows.append(f"{Path(tool).parent.name}/tar bad-footer\terror\t-\t-\t"
                    f"exit={outcome.returncode}, output={len(outcome.stdout)}")
    (ROOT / "envelope-oracles.tsv").write_text("\n".join(rows) + "\n", encoding="utf-8")
    (ROOT / "envelopes.sha256").write_text("".join(
        f"{sha256(path.read_bytes()).hexdigest()}  envelopes/{path.name}\n" for path in sorted(ENVELOPES.iterdir())
        if path.is_file()), encoding="utf-8")
    print("Verified short-read bzip2 completion and container envelope outcomes.")

if __name__ == "__main__":
    main()
