'''Container observation helpers from this study's earlier simple-filter research.'''
import hashlib
import shlex
import struct
import subprocess
import zlib
from pathlib import Path

Z_DEFAULT = "7zz"
FIXTURES = Path(__file__).resolve().parent / "fixtures"
COMMANDS = []
COMMON = ["a", "-t7z", "-mhc=off", "-mtm=off", "-mta=off", "-mtc=off", "-mmt=1"]


def run(argv, data=None, allowed=(0,), log=True):
    result = subprocess.run(argv, input=data, capture_output=True, cwd=FIXTURES)
    if log:
        source = f" [stdin sha256 {sha(data)}]" if data is not None else ""
        COMMANDS.append(f"{result.returncode}  {shlex.join(argv)}{source}")
    assert result.returncode in allowed, (argv, result.returncode, result.stdout, result.stderr)
    return result


def sha(data):
    return hashlib.sha256(data).hexdigest()


class Header:
    def __init__(self, data):
        self.data = data
        self.pos = 0

    def take(self, n):
        value = self.data[self.pos:self.pos + n]
        assert len(value) == n
        self.pos += n
        return value

    def byte(self):
        return self.take(1)[0]

    def expect(self, value):
        seen = self.byte()
        assert seen == value, (self.pos - 1, hex(seen), hex(value))

    def uint(self):
        first = self.byte()
        for extra in range(8):
            if not first & (0x80 >> extra):
                upper = first & (0x7f >> extra)
                return (upper << (8 * extra)) + int.from_bytes(self.take(extra), "little")
        return int.from_bytes(self.take(8), "little")


def uint(n):
    for extra in range(8):
        if n < (1 << (7 * (extra + 1))):
            prefix = (0xff << (8 - extra)) & 0xff
            return bytes([prefix | (n >> (8 * extra))]) + (n & ((1 << (8 * extra)) - 1)).to_bytes(extra, "little")
    return bytes([0xff]) + n.to_bytes(8, "little")


def inspect(archive):
    assert archive[:8] == bytes.fromhex("37 7a bc af 27 1c 00 04")
    assert struct.unpack_from("<I", archive, 8)[0] == zlib.crc32(archive[12:32])
    pos, length, crc = struct.unpack_from("<QQI", archive, 12)
    header = Header(archive[32 + pos:])
    assert len(header.data) == length and zlib.crc32(header.data) == crc
    for value in (1, 4, 6):
        header.expect(value)
    packpos, packcount = header.uint(), header.uint()
    header.expect(9)
    pack_sizes = [header.uint() for _ in range(packcount)]
    for value in (0, 7, 11):
        header.expect(value)
    foldercount = header.uint()
    header.expect(0)
    folders = []
    for _ in range(foldercount):
        coders = []
        input_count = output_count = 0
        for _ in range(header.uint()):
            offset = header.pos
            flags = header.byte()
            assert not flags & 0xc0
            method = header.take(flags & 0xf).hex()
            num_in, num_out = (header.uint(), header.uint()) if flags & 0x10 else (1, 1)
            properties = header.take(header.uint()).hex() if flags & 0x20 else None
            coders.append(dict(method=method, inputs=list(range(input_count, input_count + num_in)),
                               outputs=list(range(output_count, output_count + num_out)),
                               properties=properties, at=offset, until=header.pos))
            input_count += num_in
            output_count += num_out
        bonds = [(header.uint(), header.uint()) for _ in range(output_count - 1)]
        implicit = [i for i in range(input_count) if i not in {i for i, _ in bonds}]
        packed_indices = [header.uint() for _ in implicit] if len(implicit) > 1 else implicit
        assert sorted(packed_indices) == implicit
        final = {i for i in range(output_count)} - {o for _, o in bonds}
        assert len(final) == 1
        folders.append(dict(coders=coders, bonds=bonds, packed_indices=packed_indices, final=final.pop()))
    header.expect(12)
    for folder in folders:
        folder["unpack_sizes"] = [header.uint() for coder in folder["coders"] for _ in coder["outputs"]]
    packed = []
    offset = 32 + packpos
    for size in pack_sizes:
        packed.append(archive[offset:offset + size])
        offset += size
    assert offset == 32 + pos
    return dict(header_hex=header.data.hex(), folder_details=folders, packed=packed)


def write(name, data):
    path = FIXTURES / name
    path.write_bytes(data)
    path.chmod(0o644)
    return path


def add(z, name, options, inputs):
    path = FIXTURES / name
    path.unlink(missing_ok=True)
    run([z, *COMMON, *options, name, *inputs])
    return path


def assert_7z(z, path, output=None, expected_result=0):
    test = run([z, "t", path.name], allowed=(expected_result,))
    if output is not None:
        for name, original in output.items():
            extracted = run([z, "x", "-so", path.name, name]).stdout
            assert extracted == original
    return (test.stdout + test.stderr).decode(errors="replace").strip().splitlines()
