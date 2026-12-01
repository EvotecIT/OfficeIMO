"""Build small test inputs from published cpio(5) framing and fixed mutations."""

import pathlib
import struct

ROOT = pathlib.Path(__file__).resolve().parent
CONTROLS = ROOT / 'controls'


def record(name, data=b'', *, order='<', dev=0x1234, ino=0x2345, mode=0o100644,
           links=1, time=0x12345678, size=None, uid=0x3456, gid=0x4567):
    name = name + b'\x00'
    size = len(data) if size is None else size
    words = (0o070707, dev, ino, mode, uid, gid, links, 0, time >> 16,
             time & 0xFFFF, len(name), size >> 16, size & 0xFFFF)
    return struct.pack(order + '13H', *words) + name + b'\x00' * (len(name) % 2) + data + b'\x00' * (len(data) % 2)


def trailer(order='<', size=0):
    return record(b'TRAILER!!!', order=order, dev=0, ino=0, mode=0, time=0, size=size)


CONTROLS.mkdir(exist_ok=True)
regular = record(b'ab', b'XYZ')
terminal = trailer()
whole = regular + terminal
second = record(b'q', b'EF', order='>', ino=0x6789)
assert regular[26:] == b'ab\x00\x00XYZ\x00'
assert terminal[26:] == b'TRAILER!!!\x00\x00'

# Offset 29 is the name pad and offset 33 is the payload pad for `regular`.
fixtures = {
    'minimal-le': whole,
    'minimal-be': record(b'ab', b'XYZ', order='>') + trailer('>'),
    'empty-archive': terminal,
    'nonzero-record-padding': whole[:29] + b'\xb7' + whole[30:33] + b'\x6b' + whole[34:],
    'nonzero-post-trailer': whole + b'BEYOND',
    'truncated-header': regular[:25],
    'truncated-name': regular[:28],
    'truncated-name-padding': regular[:29],
    'truncated-payload': regular[:32],
    'truncated-payload-padding': regular[:33],
    'missing-trailer': regular,
    'truncated-trailer-padding': whole[:-1],
    'missing-name-nul': whole[:28] + b'Z' + whole[29:],
    'embedded-name-nul': whole[:27] + b'\x00' + whole[28:],
    'zero-name-length': whole[:20] + b'\x00\x00' + whole[22:],
    'switched-word-order': regular + second + trailer('>'),
    'bad-magic': b'\x00\x00' + whole[2:],
    'trailer-nonzero-size': regular + trailer(size=1) + b'Z\x00',
    'trailer-nonzero-name-pad': whole[:-1] + b'\x82',
    'file-size-sign-bit': record(b'ab', size=0x80000000),
    'max-file-size-no-body': record(b'ab', size=0x7FFFFFFF),
    'mtime-upper-bit-le': record(b'ab', b'XYZ', time=0x80000000) + terminal,
    'mtime-upper-bit-be': record(b'ab', b'XYZ', time=0xFFFFFFFF, order='>') + trailer('>'),
    'directory-nonzero-size': record(b'd', b'XYZ', mode=0o040755, links=2) + regular + terminal,
    'hardlink-zero-body-first': record(b'first', links=2) + record(b'last', b'XYZ', links=2) + terminal,
    'hardlink-zero-body-last': record(b'first', b'XYZ', links=2) + record(b'last', links=2) + terminal,
    'hardlink-conflicting-payloads': record(b'first', b'ABC', links=2) + record(b'last', b'XYZ', links=2) + terminal,
    'hardlink-same-inode-other-device': record(b'first', b'ABC', links=2) + record(b'last', b'XYZ', dev=3, links=2) + terminal,
    'hardlink-same-inode-single-link': record(b'first', b'ABC') + record(b'last', b'XYZ') + terminal,
    'filename-legacy-byte': record(b'caf\xe9', b'XYZ') + terminal,
    'symlink-embedded-nul': record(b's', b'ab\x00c', mode=0o120777) + regular + terminal,
}
for name, data in fixtures.items():
    (CONTROLS / f'{name}.cpio').write_bytes(data)


# Attribute the difference to the declared name length while keeping the record extent fixed.
supplemental = ROOT / 'supplemental'
supplemental.mkdir(exist_ok=True)
ordinary = record(b'ab', b'XYZ', dev=0, ino=0, time=0, uid=0, gid=0)
trailer_record = record(b'TRAILER!!!', dev=0, ino=0, mode=0, time=0, uid=0, gid=0)
(supplemental / 'duplicate-member-nul.cpio').write_bytes(
    ordinary[:20] + b'\x04' + ordinary[21:] + trailer_record)
(supplemental / 'duplicate-terminal-nul.cpio').write_bytes(
    ordinary + trailer_record[:20] + b'\x0c' + trailer_record[21:])
