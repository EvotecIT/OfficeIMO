"""Wire-only observer and authored envelope controls for one legacy RAR profile."""
from dataclasses import dataclass
import hashlib
import re
import struct
import zlib

MARKER = bytes.fromhex("526172211a0700")
FILE = struct.Struct("<IIBIIBBHI")
COMMON = struct.Struct("<HBHH")


def require(ok, message):
    if not ok:
        raise ValueError(message)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def crc(data):
    return zlib.crc32(data)


def block(kind, flags, body):
    typed = struct.pack("<BHH", kind, flags, 7 + len(body)) + body
    return struct.pack("<H", crc(typed) & 65535) + typed


@dataclass(frozen=True)
class Part:
    volume: int
    header_at: int
    data_at: int
    flags: int
    name: str
    unpacked: int
    host: int
    crc_field: int
    dos_time: int
    version: int
    method: int
    attributes: int
    packed: bytes

    @property
    def before(self):
        return bool(self.flags & 1)

    @property
    def after(self):
        return bool(self.flags & 2)

    @property
    def identity(self):
        return (self.flags & ~3, self.name, self.unpacked, self.host, self.dos_time,
                self.version, self.method, self.attributes)

    def report(self):
        return {
            "volume": self.volume, "headerAt": self.header_at, "headerSize": self.data_at - self.header_at,
            "dataAt": self.data_at, "packed": len(self.packed), "packedSha256": sha(self.packed),
            "flags": f"{self.flags:04x}", "crc": f"{self.crc_field:08x}",
            "crcDomain": "part-packed" if self.after else "member-unpacked",
        }


@dataclass(frozen=True)
class Volume:
    name: str
    main_flags: int
    parts: tuple
    footer_at: int
    footer_flags: int
    footer_crc: int
    number: int
    length: int

    def report(self):
        return {
            "name": self.name, "mainFlags": f"{self.main_flags:04x}", "endAt": self.footer_at,
            "endFlags": f"{self.footer_flags:04x}", "volumeCrc": f"{self.footer_crc:08x}",
            "volumeOrdinal": self.number, "physicalBytes": self.length,
            "memberNames": [part.name for part in self.parts],
        }


def observe_volume(path, index, mode, last, *, solid=False, host_attrs=None):
    raw = path.read_bytes()
    require(raw.startswith(MARKER), f"{path.name}: legacy marker")
    cursor = len(MARKER)
    parts = []
    main = None
    while cursor < len(raw):
        require(len(raw) - cursor >= COMMON.size, f"{path.name}: short header")
        check, kind, flags, size = COMMON.unpack_from(raw, cursor)
        data = cursor + size
        require(COMMON.size <= size <= len(raw) - cursor, f"{path.name}: header extent")
        header = raw[cursor:data]
        require(check == crc(header[2:]) & 65535, f"{path.name}: header CRC at {cursor}")
        if kind == 0x73:
            expected = 1 | (16 if mode == "new" else 0) | (256 if not index else 0) | (8 if solid else 0)
            require(cursor == 7 and size == 13 and flags == expected and not any(header[7:]),
                    f"{path.name}: main profile")
            main = flags
        elif kind == 0x74:
            require(main is not None and size >= 32, f"{path.name}: missing main or short file header")
            packed, unpacked, host, checksum, dos, version, method, name_len, attr = FILE.unpack_from(header, 7)
            require(flags & ~3 in ((0x8000, 0x8010) if solid else (0x8000,)),
                    f"{path.name}: unexpected file flags {flags:04x}")
            require((version, method, host) == (29, 0x33, 3) and attr & 0xF000 == 0x8000
                    and (host_attrs is None or attr == host_attrs), f"{path.name}: unsupported member tag")
            require(name_len > 0 and size == 32 + name_len and unpacked > 0 and 0 < packed <= len(raw) - data,
                    f"{path.name}: file or packed extent")
            name = header[32:].decode("ascii")
            require(re.fullmatch(r"[A-Z0-9.-]+", name) is not None, f"{path.name}: filename shape")
            parts.append(Part(index, cursor, data, flags, name, unpacked, host, checksum, dos, version, method, attr,
                              raw[data:data + packed]))
            data += packed
        elif kind == 0x7B:
            require(data == len(raw) and size == 20 and parts and flags == (0x400E if last else 0x400F),
                    f"{path.name}: end extent or flags")
            volume_crc, number = struct.unpack_from("<IH", header, 7)
            require(number == index and not any(header[13:]) and volume_crc == crc(raw[:cursor]),
                    f"{path.name}: volume ordinal, reserved bytes or volume CRC")
            return Volume(path.name, main, tuple(parts), cursor, flags, volume_crc, number, len(raw))
        else:
            raise ValueError(f"{path.name}: unqualified header type {kind:02x}")
        cursor = data
    raise ValueError(f"{path.name}: missing complete footer")


def observe_set(paths, sources, mode, *, solid=False):
    volumes = [observe_volume(path, index, mode, index + 1 == len(paths), solid=solid)
               for index, path in enumerate(paths)]
    chains = {}
    pending = None
    for volume in volumes:
        require(pending is None or volume.parts[0].before, "missing first continuation")
        for index, part in enumerate(volume.parts):
            require(part.before == (pending is not None), "split-before does not match pending member")
            require(not part.before or index == 0, "displaced continuation")
            require(not part.after or index + 1 == len(volume.parts), "split-after precedes another header")
            if pending is None:
                require(part.name not in chains and part.name in sources, "duplicate or unexpected member")
                chains[part.name] = []
            require(pending is None or pending == part.name, "repeated member identity differs")
            chain = chains[part.name]
            require(pending is None or part.identity == chain[0].identity,
                    "repeated member identity differs")
            plain = sources[part.name]
            require(len(plain) == part.unpacked, "member length differs from source")
            check = part.packed if part.after else plain
            require(crc(check) == part.crc_field, "part-packed or complete decoded CRC does not match")
            require(crc(plain if part.after else part.packed) != part.crc_field, "fixture CRC does not distinguish the two domains")
            chain.append(part)
            pending = part.name if part.after else None
    require(pending is None and tuple(chains) == tuple(sources), "unfinished or missing members")
    return volumes, chains


def file_header(part, data, crc_field, flags):
    name = part.name.encode("ascii")
    fields = FILE.pack(len(data), part.unpacked, part.host, crc_field, part.dos_time,
                       part.version, part.method, len(name), part.attributes)
    return block(0x74, flags, fields + name)


def resegment(part, data, plain, seams):
    starts = [0, *seams]
    stops = [*seams, len(data)]
    require(all(stop > start for start, stop in zip(starts, stops)), "seams outside packed extent")
    blobs = []
    for i, (start, stop) in enumerate(zip(starts, stops)):
        piece = data[start:stop]
        more = i + 1 != len(starts)
        flags = part.flags & ~3 | (1 if i else 0) | (2 if more else 0)
        prefix = (MARKER + block(0x73, 0x11 | (0 if i else 0x100), bytes(6))
                  + file_header(part, piece, crc(piece if more else plain), flags) + piece)
        blobs.append(prefix + block(0x7B, 0x400F if more else 0x400E,
                                   struct.pack("<IH", crc(prefix), i) + bytes(7)))
    return blobs


def recheck(raw, header_at, size):
    struct.pack_into("<H", raw, header_at, crc(raw[header_at + 2:header_at + size]) & 65535)


def repair_footer(raw, volume):
    struct.pack_into("<I", raw, volume.footer_at + 7, crc(raw[:volume.footer_at]))
    recheck(raw, volume.footer_at, len(raw) - volume.footer_at)
