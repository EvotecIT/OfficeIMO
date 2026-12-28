"""Writes AVIF fixtures with a grid, transforms, separate tile groups and extra configuration data, and the PNG each shows.

The drawings are coded without loss as RGB, so the PNG files are the drawings themselves, cropped and turned with NumPy.
Needs the same packages as GenerateChromaDepthFixtures.py.
Run: python GenerateDerivedItemFixtures.py [path of the libaom library]
"""
import struct, zlib
import numpy as np
from GenerateChromaDepthFixtures import HERE, decode, encode, encode_gray, picture, planes, sequence_header

FILES = HERE.parents[2] / 'OfficeIMO.TestAssets/Documents/Html/Qualification/AvifDerivedItems'


def box(kind, body): return struct.pack('>I', 8 + len(body)) + kind + body
def full_box(kind, body, flags=0): return box(kind, struct.pack('>I', flags) + body)
def ispe(w, h): return full_box(b'ispe', struct.pack('>II', w, h))
def pixi(channels): return full_box(b'pixi', bytes([channels] + [8] * channels))
def obu(kind, body): return bytes([kind << 3 | 2, len(body)]) + body
def crop(w, h, left, top, width, height):  # Offsets run between the centres, here in halves.
    return box(b'clap', struct.pack('>IIIIiIiI', width, 1, height, 1, 2 * left - w + width, 2, 2 * top - h + height, 2))


AUXILIARY = full_box(b'auxC', b'urn:mpeg:mpegB:cicp:systems:auxiliary:alpha\0')
COLOR = box(b'colr', b'nclx' + struct.pack('>HHHB', 1, 13, 0, 128))


def configuration(payload, gray, extra=b''):
    bits = ''.join(f'{b:08b}' for b in sequence_header(payload)[:4])
    level = bits[5:10] if bits[4] == '1' else bits[23:28]  # The full header has the operating point first.
    return box(b'av1C', bytes([0x81, int(bits[:3], 2) << 5 | int(level, 2), 28 if gray else 0, 0]) + extra)


def write(name, items, references, shown):
    """Items are (type, payload, properties); grid descriptors go into the item data box and coded pictures into the media data."""
    properties = sorted({p for _, _, mine in items for p in mine})
    inside = b''.join(payload for kind, payload, _ in items if kind == b'grid')

    def meta(offset):
        location, position = b'\x44\0' + struct.pack('>H', len(items)), 0
        for index, (kind, payload, _) in enumerate(items):
            derived = kind == b'grid'
            location += struct.pack('>HHHHII', index + 1, derived, 0, 1, position if derived else offset, len(payload))
            if derived: position += len(payload)
            else: offset += len(payload)
        entries = b''.join(full_box(b'infe', struct.pack('>HH', i + 1, 0) + kind + b'\0', 2 << 24) for i, (kind, _, _) in enumerate(items))
        links = b''.join(struct.pack('>HB', i + 1, len(mine)) + bytes(
            properties.index(p) + 1 | (128 if p[4:8] in (b'av1C', b'clap', b'irot', b'imir') else 0) for p in mine) for i, (_, _, mine) in enumerate(items))
        return full_box(b'meta', full_box(b'hdlr', b'\0\0\0\0pict' + bytes(13)) + full_box(b'pitm', b'\0\1') + full_box(b'iloc', location, 1 << 24) +
            full_box(b'iinf', struct.pack('>H', len(items)) + entries) +
            (full_box(b'iref', b''.join(box(kind, struct.pack(f'>HH{len(to)}H', of, len(to), *to)) for kind, of, to in references)) if references else b'') +
            box(b'iprp', box(b'ipco', b''.join(properties)) + full_box(b'ipma', struct.pack('>I', len(items)) + links)) +
            (box(b'idat', inside) if inside else b''))

    head = box(b'ftyp', b'avif\0\0\0\0avifmif1miaf')
    media = b''.join(payload for kind, payload, _ in items if kind != b'grid')
    (FILES / f'avif-{name}.avif').write_bytes(head + meta(len(head) + len(meta(0)) + 8) + box(b'mdat', media))
    chunk = lambda kind, body: struct.pack('>I', len(body)) + kind + body + struct.pack('>I', zlib.crc32(kind + body))
    rows = b''.join(b'\0' + row.tobytes() for row in shown.astype(np.uint8))
    (FILES / f'avif-{name}.png').write_bytes(b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', shown.shape[1], shown.shape[0], 8, 6, 0, 0, 0)) +
        chunk(b'IDAT', zlib.compress(rows, 9)) + chunk(b'IEND', b''))


def coded(source, options):
    payload = encode(source, 'rgb', 8, {'cpu-used': 2, 'tune-content': 'screen', **options}, lossless=True)
    assert decode(payload, 'libdav1d') == [p.astype('<u2').tobytes() for p in source]
    return payload


def rgba(source, alpha): return np.stack([source[2], source[0], source[1], alpha], -1)


def grid():
    w, h, size = 100, 90, 64
    source = planes(picture(2 * size, 2 * size, True), 'rgb', 8)
    y, x = np.mgrid[0:2 * size, 0:2 * size]
    alpha = np.where((x - 50) ** 2 + (y - 45) ** 2 < 900, 255, x).astype(np.uint16)
    transforms = [crop(w, h, 20, 10, 71, 60), box(b'irot', b'\1'), box(b'imir', b'\1')]
    descriptor = bytes([0, 0, 1, 1]) + struct.pack('>HH', w, h)
    tiles, alphas = [], []
    for top in (0, size):
        for left in (0, size):
            area = np.s_[top:top + size, left:left + size]
            payload = coded([p[area] for p in source], {})
            tiles.append((b'av01', payload, [configuration(payload, False), ispe(size, size), pixi(3), COLOR]))
            payload = encode_gray(alpha[area], 8, True, crf=0)
            assert decode(payload, 'libdav1d') == [alpha[area].astype('<u2').tobytes()]
            alphas.append((b'av01', payload, [configuration(payload, True), ispe(size, size), pixi(1), AUXILIARY]))
    items = [(b'grid', descriptor, [ispe(w, h), pixi(3), COLOR] + transforms), *tiles, (b'grid', descriptor, [ispe(w, h), pixi(1), AUXILIARY] + transforms), *alphas]
    shown = np.rot90(rgba(source, alpha)[10:70, 20:91])[:, ::-1]
    write('grid-crop-turned', items, [(b'dimg', 1, [2, 3, 4, 5]), (b'dimg', 6, [7, 8, 9, 10]), (b'auxl', 6, [1])], shown)


def tile_groups():
    size = 128
    source = planes(picture(size, size, True), 'rgb', 8)
    payload = coded(source, {'tile-columns': 1, 'tile-rows': 1, 'num-tile-groups': 2})
    kinds, p = [], 0
    while p < len(payload):
        start, kind, length, shift, p = p, payload[p] >> 3 & 15, 0, 0, p + 1
        while True:
            length |= (payload[p] & 127) << shift; shift += 7; p += 1
            if payload[p - 1] < 128: break
        p += length
        kinds.append(kind)
        if kind == 1: after = p
    assert kinds.count(3) == 1 and kinds.count(4) == 2, kinds
    light = obu(5, bytes([1]) + struct.pack('>HH', 1000, 400) + b'\x80')  # Content light level, which changes no pixels.
    payload = payload[:after] + light + payload[after:]
    mine = [configuration(payload, False, obu(1, sequence_header(payload)) + light), ispe(size, size), pixi(3), COLOR, box(b'irot', b'\2')]
    write('tile-groups', [(b'av01', payload, mine)], [], rgba(source, np.full((size, size), 255))[::-1, ::-1])


if __name__ == '__main__':
    FILES.mkdir(exist_ok=True)
    grid()
    tile_groups()
