#!/usr/bin/env python3
"""Regenerate inert Unix compress fixtures using pinned native black-box tools."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

from oracle_io import RawArchive
from wire_probe import noise, trace


PINS = {
    "ncompress": "20b908229ab9c83f9c188103e056dc0ec4af6ed854470401fa8d9e7d87e27648",
    "gzip": "afea077ce127d4fa9ad410d3066ba2b54dea19c0b44f04adf56c72d5f7b7a9bb",
    "seven_zip": "f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5",
    "libarchive": "2d8605282b26359a0994017373bff09fc7c9a6ed9ab7e1a4fd980b8ffcf1cd40",
    "gnu_tar": "3ee2c3c0b4dd9aacebfd2f0fbae44bad36348203acff78a44888dd58c05f811c",
    "windows_bsdtar": "a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e",
}

Z_MAGIC = bytes.fromhex("1f9d")
MAIN_READERS = ("ncompress", "gzip", "seven_zip", "libarchive")


def sha(data):
    return hashlib.sha256(data).hexdigest()


def describe(data):
    return {"bytes": len(data), "sha256": sha(data)}


def tool_env():
    env = dict(os.environ, LC_ALL="C", TZ="UTC")
    for option in ("GZIP", "TAR_OPTIONS", "POSIXLY_CORRECT"):
        env.pop(option, None)
    return env


def run(argv, *, cwd=None, data=None, check=False):
    result = subprocess.run(argv, cwd=cwd, input=data, capture_output=True, timeout=30,
                            check=check, env=tool_env())
    if result.returncode < 0:
        raise RuntimeError(f"{Path(argv[0]).name} terminated by signal {-result.returncode}")
    return result


def packed(codes, width, *, align=False, fill=0):
    """Assemble explicitly authored test codes; no compression or decompression."""
    word = 0
    limit = 1 << width
    for index, value in enumerate(codes):
        code = int(value)
        if not 0 <= code < limit:
            raise ValueError(f"{code} does not fit in {width} bits")
        word |= code << (width * index)
    valid_bits = len(codes) * width
    length = ((len(codes) + 7) // 8) * width if align else (valid_bits + 7) // 8
    if fill:
        word |= ((1 << (length * 8 - valid_bits)) - 1) << valid_bits
    return word.to_bytes(length, 'little')


def wrap(flags, *parts):
    return Z_MAGIC + bytes([flags]) + b"".join(parts)


def snapshot_tools(tool_paths, scratch):
    tools = {}
    for name, source in tool_paths.items():
        binary = source.resolve(strict=True).read_bytes()
        digest = sha(binary)
        if digest != PINS[name]:
            raise RuntimeError(f"{name} binary SHA-256 differs ({digest})")
        folder = scratch / name
        folder.mkdir(mode=0o700)
        target = folder / ("compress" if name == "ncompress" else source.name)
        target.write_bytes(binary)
        target.chmod(0o400 if name == "libarchive" else 0o500)
        tools[name] = target
    return tools


def check_ncompress_rejection(result, name, wire):
    if result.returncode == 0:
        return
    if len(wire) < 3 or not wire.startswith(Z_MAGIC):
        expected_status, diagnostic = 1, b"stdin: not in compressed format"
    elif (width := wire[2] & 31) > 16:
        expected_status = 4
        diagnostic = f"stdin: compressed with {width} bits, can only handle 16 bits".encode("ascii")
    else:
        expected_status, diagnostic = 1, b"uncompress: corrupt input"
    if result.returncode != expected_status or result.stderr.splitlines()[-1:] != [diagnostic]:
        raise RuntimeError(f"ncompress failed to read {name}: exit {result.returncode}, stderr {result.stderr!r}")


class Replay:
    def __init__(self, tools, target):
        self.tools = tools
        self.raw = RawArchive(self.tools["libarchive"])
        self.target = target.resolve()
        self.target.mkdir()
        self.fixtures = self.target / "fixtures"
        self.plaintext = self.target / "plaintext"
        self.fixtures.mkdir()
        self.plaintext.mkdir()
        self.observations = {
            "schemaVersion": 1,
            "toolVersions": self.versions(),
            "binarySha256": PINS,
            "cases": {},
        }

    def versions(self):
        def first_line(key, argument):
            return run([self.tools[key], argument], check=True).stdout.decode(errors="replace").strip().splitlines()[0]

        return {
            "ncompress": first_line("ncompress", "-V"),
            "gzip": first_line("gzip", "--version"),
            "seven_zip": first_line("seven_zip", "i"),
            "libarchive": self.raw.so.archive_version_string().decode(),
            "gnu_tar": first_line("gnu_tar", "--version"),
            "windows_bsdtar": first_line("windows_bsdtar", "--version"),
        }

    def read_case(self, name, wire, plain=None, *, source, exact=(), rejects=(), measure=False, grow9=False):
        if name in self.observations["cases"]:
            raise ValueError(f"duplicate fixture name {name}")
        path = self.fixtures / name
        path.write_bytes(wire)
        outcomes = {}
        for reader in ("ncompress", "gzip"):
            child = run([self.tools[reader], "-dc"], cwd=self.fixtures, data=wire)
            if reader == "ncompress":
                check_ncompress_rejection(child, name, wire)
            outcomes[reader] = (child.returncode, child.stdout)
        child = run([self.tools["seven_zip"], "x", "-so", "-tZ", name], cwd=self.fixtures)
        if child.returncode not in (0, 2):
            raise RuntimeError(f"7-Zip could not complete its read of {name}: exit {child.returncode}")
        outcomes["seven_zip"] = (child.returncode, child.stdout)
        status, decoded, _ = self.raw.read(wire)
        outcomes["libarchive"] = (status, decoded)
        result = {"source": source, "encoded": describe(wire), "oracles": {}}
        if plain is not None:
            (self.plaintext / (name + ".plain")).write_bytes(plain)
            result["expectedPlaintext"] = describe(plain)
        for reader, (exit_code, data) in outcomes.items():
            matched = None if plain is None else data == plain
            result["oracles"][reader] = {"exit": exit_code, **describe(data), "matchesExpected": matched}
            if reader in exact and (exit_code != 0 or matched is not True):
                raise RuntimeError(f"{reader} did not reproduce exact plaintext for {name}: {exit_code}, {len(data)} bytes")
            if reader in rejects and exit_code == 0:
                raise RuntimeError(f"{reader} unexpectedly accepted {name}")
        if measure:
            result["wireTrace"] = trace(wire, grow9=grow9)
        self.observations["cases"][name] = result
        return path

    def native(self, name, plain, maximum, *, exact=MAIN_READERS, rejects=(), measure=True):
        wire = run([self.tools["ncompress"], "-cf", "-b", str(maximum)], data=plain, check=True).stdout
        expected = min(16, max(9, maximum))
        if wire[:3] != wrap(128 | expected):
            raise RuntimeError(f"native producer wrote unexpected flags for {name}")
        return self.read_case(name, wire, plain, source=f"ncompress -cf -b {maximum}", exact=exact,
                              rejects=rejects, measure=measure)

    def verify_tar(self):
        sources = self.target / "tar-input"
        sources.mkdir()
        (sources / "nested").mkdir()
        members = {
            "intro.txt": b"Unix compress TAR fixture\n",
            "nested/page.dat": bytes(range(256)) + b"Archive member bytes\x00" * 24,
        }
        for name, plain in members.items():
            (sources / name).write_bytes(plain)
        tar = run([self.tools["gnu_tar"], "--format=ustar", "--blocking-factor=1", "--numeric-owner",
                   "--owner=0", "--group=0", "--mode=644", "--mtime=@946684800",
                   "-C", sources, "-cf", "-", "--", *members], check=True).stdout
        path = self.native("native-ustar.tar.Z", tar, 12)
        win_path = run(["wslpath", "-w", path], check=True).stdout.decode().strip()
        checks = {}
        for reader, listing, member_args, stdin in (
            ("windows_bsdtar", ["-tf", win_path], ["-xOf", win_path], None),
            ("gnu_tar", ["-tf", "-"], ["-xOf", "-"], tar),
        ):
            tool = self.tools[reader]
            listed = run([tool, *listing], data=stdin, check=True).stdout.decode("ascii").splitlines()
            if listed != list(members):
                raise RuntimeError(f"{reader} read unexpected TAR names {listed!r}")
            for name, plain in members.items():
                extracted = run([tool, *member_args, name], data=stdin, check=True).stdout
                if extracted != plain:
                    raise RuntimeError(f"{reader} read unexpected bytes for {name}")
            checks[reader] = {"namesInOrder": listed,
                              "exactMembers": {name: describe(plain) for name, plain in members.items()}}
        self.observations["tarReaderChecks"] = checks

    def save(self):
        paths = sorted([*self.fixtures.iterdir(), *self.plaintext.iterdir()])
        manifest = self.target / "SHA256SUMS"
        manifest.write_text("".join(f"{sha(path.read_bytes())}  {path.relative_to(self.target).as_posix()}\n"
                                    for path in paths), encoding="ascii")
        (self.target / "observations.json").write_text(json.dumps(self.observations, indent=2) + "\n",
                                                       encoding="ascii")
        print(f"{len(self.observations['cases'])} archive cases, {len(paths)} fixture/plaintext hashes")
        print(f"Manifest SHA-256 {sha(manifest.read_bytes())}")


def native_cases(replay):
    first = noise(135168, b"alpha")
    second = noise(135168, b"omega")
    replay.native("native-empty.Z", b"", 16)
    replay.native("native-byte.Z", b"A", 16)
    replay.native("native-width9-before-fill.Z", b"abc" * 20, 9)
    replay.native("native-width9-at-fill.Z", noise(256, b"maximum-9"), 9)
    prefix9 = noise(256, b"maximum-9")
    replay.native("native-width9-ambiguous.Z", prefix9 + bytes([0, 2]), 9, exact=())
    ambiguity = replay.observations["cases"]["native-width9-ambiguous.Z"]
    misleading = describe(prefix9 + bytes([0, 1]))
    for oracle in ("ncompress", "gzip", "seven_zip", "libarchive"):
        result = ambiguity["oracles"][oracle]
        if result != {"exit": 0, **misleading, "matchesExpected": False}:
            raise RuntimeError(f"{oracle} did not reproduce the silent maxbits=9 ambiguity")
    ambiguity["knownWrongOutput"] = misleading
    replay.native("native-width9-over-fill.Z", noise(16384, b"maximum-9"), 9,
                  exact=(), rejects=MAIN_READERS)
    for width in range(10, 17):
        replay.native(f"native-width{width}.Z", first, width)
    adaptive = first[:18000] + b"quad" * 12000 + second[:54000]
    for width in (10, 12):
        replay.native(f"native-width{width}-clear.Z", adaptive, width)
        events = replay.observations["cases"][f"native-width{width}-clear.Z"]["wireTrace"]["events"]
        resets = [event for event in events if event[0] == "clear"]
        if len(resets) < 2 or not any(event[3] > event[2] for event in resets):
            raise RuntimeError(f"native width {width} did not reproduce padded reset witness")

    replay.verify_tar()


def header_controls(replay):
    source = "one authored 9-bit literal in a header probe"
    for width in range(32):
        exact = MAIN_READERS if 9 <= width <= 16 else ()
        rejects = MAIN_READERS if width > 16 else ("seven_zip",) if width < 9 else ()
        replay.read_case(f"hand-header-width-{width:02}.Z", wrap(128 | width, packed([65], 9)), b"A",
                         source=source, exact=exact, rejects=rejects)
    for reserved in (32, 64, 96):
        replay.read_case(f"hand-reserved-{reserved:02x}.Z", wrap(0x8c | reserved, packed([65], 9)), b"A",
                         source=source, exact=("ncompress",), rejects=("seven_zip", "libarchive"))
    for name, wire in {
        "empty-file": b"", "one-byte-header": Z_MAGIC[:1],
        "two-byte-header": Z_MAGIC, "wrong-magic": b"\x1f\x8b\x89",
    }.items():
        replay.read_case(f"hand-{name}.Z", wire, source="incomplete or different signature")


def dictionary_controls(replay):
    def control(name, wire, plain=None, *, exact=MAIN_READERS, rejects=(), measure=False, grow9=False):
        return replay.read_case(f"hand-{name}.Z", wire, plain, source="explicitly authored LZW codewords",
                                exact=exact, rejects=rejects, measure=measure, grow9=grow9)

    control("block-equal-next", wrap(0x8c, packed([65, 257], 9)), b"AAA", measure=True)
    control("non-block-equal-next", wrap(0x0c, packed([65, 256], 9)), b"AAA", measure=True)
    control("block-bad-first", wrap(0x8c, packed([257], 9)), exact=(),
            rejects=("ncompress", "gzip", "seven_zip"))
    control("block-bad-later", wrap(0x8c, packed([65, 258], 9)), exact=(), rejects=MAIN_READERS)
    control("chain-growth", wrap(0x8c, packed([65, *range(257, 321)], 9)),
            b"A" * (65 * 66 // 2), measure=True)
    control("final-padding-ones", wrap(0x8c, packed([65], 9, fill=1)), b"A",
            exact=("ncompress", "gzip", "libarchive"), rejects=("seven_zip",))
    control("partial-first-code", wrap(0x8c, b"A"), b"",
            exact=("ncompress", "gzip", "libarchive"), rejects=("seven_zip",))
    control("truncation-indistinguishable", wrap(0x8c, packed([65, 66, 64], 9)[:-1]), b"AB")

    block_left = list(range(256))
    non_block_left = block_left + [65]
    right = list(range(240, 248))
    control("block-grow10", wrap(0x8a, packed(block_left, 9), packed(right, 10)),
            bytes(block_left + right), measure=True)
    control("non-block-grow10", wrap(0x0a, packed(non_block_left, 9, align=True), packed(right, 10)),
            bytes(non_block_left + right), exact=("ncompress", "gzip", "seven_zip"), measure=True)
    control("non-block-grow10-padding-ones", wrap(0x0a, packed(non_block_left, 9, align=True, fill=1),
                                                   packed(right, 10)),
            bytes(non_block_left + right), exact=("ncompress", "gzip", "seven_zip"), measure=True)
    runs = [non_block_left]
    for width in range(10, 16):
        runs.append(list(range(256)) * (1 << (width - 9)))
    runs.append(right)
    control("non-block-grow16", wrap(0x10, *(packed(run, width, align=(width == 9))
                                            for width, run in enumerate(runs, 9))),
            bytes(value for run in runs for value in run), exact=("ncompress", "gzip", "seven_zip"), measure=True)
    control("non-block-grow10-no-gap", wrap(0x0a, packed(non_block_left, 9), packed(right, 10)),
            exact=(), rejects=("ncompress", "gzip", "seven_zip"))
    control("non-block-eof-at-saturation", wrap(0x0a, packed(non_block_left, 9)), bytes(non_block_left),
            exact=("ncompress", "gzip", "seven_zip"), measure=True)
    control("header9-keeps-nine", wrap(0x89, packed(block_left + right, 9)), bytes(block_left + right),
            exact=(), rejects=MAIN_READERS, measure=True)
    control("header9-widens-ten", wrap(0x89, packed(block_left, 9), packed(right, 10)),
            bytes(block_left + right), measure=True, grow9=True)

    post = packed([67, 68, 257], 9)
    control("early-clear", wrap(0x8c, packed([65, 66, 256], 9, align=True), post), b"ABCDCD",
            exact=("ncompress", "gzip", "seven_zip"), measure=True)
    control("early-clear-padding-ones", wrap(0x8c, packed([65, 66, 256], 9, align=True, fill=1), post),
            b"ABCDCD", exact=("ncompress", "gzip", "seven_zip"), measure=True)
    control("early-clear-no-gap", wrap(0x8c, packed([65, 66, 256], 9), post),
            exact=())
    control("terminal-clear", wrap(0x8c, packed([65, 66, 256], 9, align=True)), b"AB",
            exact=("ncompress", "gzip", "seven_zip"))
    control("terminal-clear-truncated-padding", wrap(0x8c, packed([65, 66, 256], 9)), b"AB",
            exact=("ncompress", "gzip", "seven_zip"))
    control("initial-clear", wrap(0x8c, packed([256], 9, align=True), packed([65], 9)), exact=(),
            rejects=("ncompress", "gzip"))
    control("consecutive-clear", wrap(0x8c, packed([65, 256], 9, align=True),
                                     packed([256], 9, align=True), packed([65], 9)),
            b"AA", exact=("ncompress", "gzip", "seven_zip"))
    control("post-clear-nonliteral", wrap(0x8c, packed([65, 256], 9, align=True), packed([257], 9)),
            exact=(), rejects=("ncompress", "gzip", "seven_zip"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ncompress", required=True, type=Path)
    parser.add_argument("--seven-zip", required=True, type=Path)
    parser.add_argument("--gzip", default=Path("/usr/bin/gzip"), type=Path)
    parser.add_argument("--libarchive", default=Path("/usr/lib/x86_64-linux-gnu/libarchive.so.13.7.2"), type=Path)
    parser.add_argument("--gnu-tar", default=Path("/usr/bin/tar"), type=Path)
    parser.add_argument("--windows-bsdtar", default=Path("/mnt/c/Windows/System32/tar.exe"), type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = vars(parser.parse_args())
    output = args["output"].resolve()
    with TemporaryDirectory(prefix="unix-compress-oracles-", dir=output.parent) as scratch:
        tools = snapshot_tools({name: args[name] for name in PINS}, Path(scratch))
        replay = Replay(tools, output)
        native_cases(replay)
        header_controls(replay)
        dictionary_controls(replay)
        replay.save()


if __name__ == "__main__":
    main()
