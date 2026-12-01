"""Read the documented structure of the tiny local 7z AES experiments."""
from collections import namedtuple
from dataclasses import dataclass
import bz2
from hashlib import sha256
import lzma
import struct
import zlib

from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes

AES = bytes.fromhex("06f10701")
COPY = b"\x00"
LZMA = b"\x03\x01\x01"
LZMA2 = b"\x21"
BZIP2 = b"\x04\x02\x02"
MAGIC = bytes.fromhex("377abcaf271c0004")
Property = namedtuple("Property", "power salt iv")


class Cursor:
    def __init__(self, value):
        self.value = value
        self.position = 0

    def take(self, count):
        assert 0 <= count <= len(self.value) - self.position
        before = self.position
        self.position += count
        return self.value[before:self.position]

    def byte(self):
        return self.take(1)[0]

    def expect(self, wanted):
        assert self.byte() == wanted, (self.position, wanted)

    def number(self):
        first = self.byte()
        width = 0
        while width < 8 and first & (0x80 >> width):
            width += 1
        high = 0 if width == 8 else first & ((1 << (7 - width)) - 1)
        return (high << (8 * width)) | int.from_bytes(self.take(width), "little")

    def end(self):
        assert self.position == len(self.value)


def field(number):
    assert 0 <= number < 1 << 64
    for extra in range(8):
        if number < 1 << (7 + extra * 7):
            high = (256 - (1 << (8 - extra))) | (number >> (8 * extra))
            return bytes([high]) + (number % (1 << (8 * extra))).to_bytes(extra, "little")
    return b"\xff" + number.to_bytes(8, "little")


def crc(data):
    return zlib.crc32(data)


def crc_bytes(data, override=None):
    return struct.pack("<I", crc(data) if override is None else override)


def unpack_crc(c):
    return struct.unpack("<I", c.take(4))[0]


def digest_list(c, count):
    all_defined = c.byte()
    assert all_defined in (0, 1)
    bits = c.take((count + 7) // 8) if not all_defined else b""
    return [unpack_crc(c) if all_defined or bits[index // 8] >> (7 - index % 8) & 1 else None
            for index in range(count)]


@dataclass
class Folder:
    coders: list
    binds: list
    unpack: list
    crc: int | None
    pack_pos: int
    pack_size: int
    pack_crc: int | None
    substreams: list
    subcrcs: list


def streams(c):
    c.expect(6)
    pack_pos = c.number()
    pack_count = c.number()
    assert 1 <= pack_count <= 10
    c.expect(9)
    pack_sizes = [c.number() for _ in range(pack_count)]
    next_id = c.byte()
    pack_crcs = digest_list(c, pack_count) if next_id == 10 else [None] * pack_count
    if next_id == 10:
        next_id = c.byte()
    assert next_id == 0

    c.expect(7)
    c.expect(11)
    assert c.number() == pack_count
    c.expect(0)
    graphs = []
    for _ in range(pack_count):
        coder_count = c.number()
        assert 1 <= coder_count <= 3
        coders = []
        for _ in range(coder_count):
            flags = c.byte()
            assert 0 < (flags & 15) <= 8 and flags & 0xD0 == 0
            method = c.take(flags & 15)
            properties = c.take(c.number()) if flags & 0x20 else b""
            coders.append((method, properties))
        binds = [(c.number(), c.number()) for _ in range(coder_count - 1)]
        assert binds == [(index + 1, index) for index in range(coder_count - 1)]
        graphs.append((coders, binds))
    c.expect(12)
    lengths = [[c.number() for _ in coders] for coders, _ in graphs]
    next_id = c.byte()
    folder_crcs = digest_list(c, pack_count) if next_id == 10 else [None] * pack_count
    if next_id == 10:
        next_id = c.byte()
    assert next_id == 0

    counts = [1] * pack_count
    sizes = [[size[-1]] for size in lengths]
    subcrcs = [[value] for value in folder_crcs]
    next_id = c.byte()
    if next_id == 8:
        field_id = c.byte()
        if field_id == 13:
            counts = [c.number() for _ in range(pack_count)]
            field_id = c.byte()
        if field_id == 9:
            sizes = [[c.number() for _ in range(count - 1)] for count in counts]
            for index, count in enumerate(counts):
                if count:
                    sizes[index].append(lengths[index][-1] - sum(sizes[index]))
            field_id = c.byte()
        else:
            assert counts == [1] * pack_count
        explicit = sum(count for count, digest in zip(counts, folder_crcs) if count != 1 or digest is None)
        digests = iter(digest_list(c, explicit) if field_id == 10 else [None] * explicit)
        subcrcs = [(list(next(digests) for _ in range(count)) if count != 1 or folder_crc is None else [folder_crc])
                   for count, folder_crc in zip(counts, folder_crcs)]
        if field_id == 10:
            field_id = c.byte()
        assert field_id == 0
        next_id = c.byte()
    assert next_id == 0
    result = []
    for graph, length, folder_crc, size, pack_crc, members, member_crcs in zip(
            graphs, lengths, folder_crcs, pack_sizes, pack_crcs, sizes, subcrcs):
        result.append(Folder(*graph, length, folder_crc, pack_pos, size, pack_crc, members, member_crcs))
        pack_pos += size
    return result


def read_next(archive):
    assert len(archive) >= 32 and archive[:6] == MAGIC[:6]
    assert crc(archive[12:32]) == struct.unpack_from("<I", archive, 8)[0]
    offset, size, digest = struct.unpack_from("<QQI", archive, 12)
    assert 32 + offset + size == len(archive)
    value = archive[32 + offset:]
    assert crc(value) == digest
    return archive[32:32 + offset], value


def aes_properties(data):
    if not data:
        return Property(0, b"", b"\0" * 16)
    first = data[0]
    power = first & 63
    if first & 192 == 0:
        assert len(data) == 1
        return Property(power, b"", b"\0" * 16)
    assert len(data) >= 2
    salt_size = (first >> 7) + (data[1] >> 4)
    iv_size = ((first >> 6) & 1) + (data[1] & 15)
    assert len(data) == 2 + salt_size + iv_size
    return Property(power, data[2:2 + salt_size], data[2 + salt_size:].ljust(16, b"\0"))


def key_for(password, props, mode="utf-16le"):
    password_bytes = password.encode(mode)
    if props.power == 63:
        return (props.salt + password_bytes)[:32].ljust(32, b"\0")
    assert props.power <= 20
    digest = sha256()
    prefix = props.salt + password_bytes
    for index in range(1 << props.power):
        digest.update(prefix)
        digest.update(index.to_bytes(8, "little"))
    return digest.digest()


def cbc(value, key, iv, encrypt=False):
    algorithm = Cipher(algorithms.AES(key), modes.CBC(iv))
    worker = algorithm.encryptor() if encrypt else algorithm.decryptor()
    return worker.update(value) + worker.finalize()


def decode_folder(pack, folder, password, aes_details):
    packed = pack[folder.pack_pos:folder.pack_pos + folder.pack_size]
    assert len(packed) == folder.pack_size
    if folder.pack_crc is not None:
        assert crc(packed) == folder.pack_crc, "stored pack CRC mismatch"
    for (method, properties), size in zip(folder.coders, folder.unpack):
        if method == AES:
            props = aes_properties(properties)
            key = key_for(password, props)
            assert len(packed) == (size + 15) // 16 * 16
            material = cbc(packed, key, props.iv)
            aes_details.append((properties.hex(), props.power, props.salt.hex(), props.iv.hex(), size,
                                len(packed), material[size:].hex(), sha256(key).hexdigest()))
            packed = material[:size]
        elif method == COPY:
            assert not properties and len(packed) == size
        elif method == LZMA or method == LZMA2:
            if method == LZMA:
                assert len(properties) == 5
                n, dictionary = struct.unpack("<BI", properties)
                lc = n % 9
                lp = (n // 9) % 5
                pb = n // 45
                filters = [{"id": lzma.FILTER_LZMA1, "lc": lc, "lp": lp, "pb": pb, "dict_size": dictionary}]
            else:
                assert len(properties) == 1 and properties[0] < 40
                p = properties[0]
                filters = [{"id": lzma.FILTER_LZMA2, "dict_size": (2 | (p & 1)) << ((p >> 1) + 11)}]
            # 7z's LZMA1 producer can omit EOS and uses the independently declared output size.
            maximum = size if method == LZMA else size + 1
            decoder = lzma.LZMADecompressor(format=lzma.FORMAT_RAW, filters=filters)
            packed = decoder.decompress(packed, max_length=maximum)
            if method == LZMA2:
                assert decoder.eof and not decoder.unused_data, "LZMA2 must end at the packed boundary"
        elif method == BZIP2:
            packed = bz2.decompress(packed)
        else:
            raise AssertionError(method.hex())
        assert len(packed) == size
    if folder.crc is not None:
        assert crc(packed) == folder.crc
    offset = 0
    split = []
    for size, checksum in zip(folder.substreams, folder.subcrcs):
        value = packed[offset:offset + size]
        assert len(value) == size
        if checksum is not None:
            assert crc(value) == checksum, "decoded substream CRC mismatch"
        split.append(value)
        offset += size
    assert offset == len(packed)
    return packed, split


def read_files(c):
    count = c.number()
    assert count <= 10
    empty = list([False] * count)
    names = []
    while (prop := c.byte()) != 0:
        payload = c.take(c.number())
        if prop == 14:
            empty = [bool(payload[index // 8] >> (7 - index % 8) & 1) for index in range(count)]
        elif prop == 17:
            assert payload[0] == 0
            names = payload[1:].decode("utf-16le").split("\0")
            assert names.pop() == "" and len(names) == count
    return names, empty


def inspect(archive, header_password, data_password):
    pack, next_header = read_next(archive)
    header = Cursor(next_header)
    header_details = []
    data_details = []
    header_folders = []
    if next_header[:1] == b"\x17":
        header.expect(23)
        header_folders = streams(header)
        header.end()
        assert len(header_folders) == 1
        header_value, _ = decode_folder(pack, header_folders[0], header_password, header_details)
        header = Cursor(header_value)
    header.expect(1)
    prop = header.byte()
    data_folders = streams(header) if prop == 4 else []
    if prop == 4:
        prop = header.byte()
    assert prop == 5
    names, empty = read_files(header)
    header.expect(0)
    header.end()
    decoded = iter(value for folder in data_folders for value in decode_folder(pack, folder, data_password, data_details)[1])
    files = {name: b"" if is_empty else next(decoded) for name, is_empty in zip(names, empty)}
    assert next(decoded, None) is None
    return files, (header_folders, data_folders), (header_details, data_details)


def block_layout(n):
    return (n + 15) // 16 * 16


def aes_encrypt(raw, props, password, pad_byte=b"\0"):
    pp = aes_properties(props)
    key = key_for(password, pp)
    return cbc(raw + pad_byte * (block_layout(len(raw)) - len(raw)), key, pp.iv, True)


def encode_stream(packed, offset, raw, props, *, packed_crc=True, raw_crc=True,
                  declared_size=None, stored_pack_crc=None, crc_as_substream=False):
    coder = bytes([0x04 if props is None else 0x24]) + AES
    if props is not None:
        coder += field(len(props)) + props
    pack = b"\x06" + field(offset) + b"\x01\x09" + field(len(packed))
    if packed_crc:
        pack += b"\x0a\x01" + crc_bytes(packed, stored_pack_crc)
    unpack = b"\x07\x0b\x01\x00\x01" + coder + b"\x0c" + field(len(raw) if declared_size is None else declared_size)
    if raw_crc and not crc_as_substream:
        unpack += b"\x0a\x01" + crc_bytes(raw)
    substream = b"\x08\x0a\x01" + crc_bytes(raw) + b"\x00" if raw_crc and crc_as_substream else b""
    return pack + b"\x00" + unpack + b"\x00" + substream + b"\x00"


def plain_header(pack, raw, properties, *, crc_as_substream=True, **options):
    name = b"\0" + "payload.bin\0".encode("utf-16le")
    stream_section = b"\x04" + encode_stream(pack, 0, raw, properties, crc_as_substream=crc_as_substream, **options)
    return b"\x01" + stream_section + b"\x05\x01\x11" + field(len(name)) + name + b"\x00\x00"


def create_archive(pack, next_header):
    start_fields = struct.pack("<QQ", len(pack), len(next_header)) + crc_bytes(next_header)
    return MAGIC + crc_bytes(start_fields) + start_fields + pack + next_header
