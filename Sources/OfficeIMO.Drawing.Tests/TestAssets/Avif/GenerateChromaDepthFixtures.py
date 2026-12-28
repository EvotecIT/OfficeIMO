"""Writes the 4:4:4, 4:2:2, RGB and twelve-bit AVIF fixtures and their expected planes.

Needs PyAV (15.1.0 was used), whose wheels carry libaom and dav1d, and NumPy. The pictures are drawn here and encoded
with libaom. The expected planes come from dav1d and must equal those of libaom's own decoder.
Run: python GenerateChromaDepthFixtures.py [path of the libaom library]
"""
import base64, ctypes as C, gzip, json, pathlib, struct, sys
import av, numpy as np

HERE = pathlib.Path(__file__).resolve().parent
FILES = HERE.parents[2] / 'OfficeIMO.TestAssets/Documents/Html/Qualification/AvifChromaDepth'


def libaom():
    if len(sys.argv) > 1: return sys.argv[1]
    package = pathlib.Path(av.__file__).resolve().parent  # Wheels keep it in av/.dylibs (macOS) or av.libs (Linux, Windows).
    found = [f for folder in (package / '.dylibs', package.parent / 'av.libs') for f in sorted(folder.glob('libaom*'))]
    if not found: sys.exit('libaom was not found next to PyAV. Pass the path of the library as the first argument.')
    return str(found[0])


AOM = C.CDLL(libaom())
AOM.aom_codec_av1_cx.restype = AOM.aom_img_alloc.restype = AOM.aom_codec_get_cx_data.restype = C.c_void_p


def picture(w, h, screen):
    y, x = np.mgrid[0:h, 0:w].astype(float)
    if not screen:
        a = np.stack([.5 + .4 * np.sin(x / 9 + y / 13 + k) + .06 * np.sin(x * y / 40 + k) for k in range(3)], -1)
        a[(x - w * .6) ** 2 + (y - h * .4) ** 2 < (h * .3) ** 2] = [.9, .1, .2]
        return np.clip(a, 0, 1)
    a = np.ones((h, w, 3)) * [.95, .95, .9]
    glyph = np.random.default_rng(1).random((3, 9, 7)) > .5
    for j in range(0, h - 9, 12):
        for i in range(0, w - 7, 9):
            a[j:j + 9, i:i + 7][glyph[(i // 9 + j // 12) % 3]] = [[.1, .1, .1], [.8, .1, .1], [.1, .2, .8]][(i // 9) % 3]
    return a


def planes(a, layout, depth):
    top, s = (1 << depth) - 1, 1 << depth - 8
    whole = lambda v: np.clip(np.floor(v + .5), 0, top).astype(np.uint16)
    if layout == 'rgb': return [whole(a[..., k] * top) for k in (1, 2, 0)]
    y = a @ [.299, .587, .114]
    result = [whole((16 + 219 * y) * s)]
    for c in ((a[..., 2] - y) / 1.772, (a[..., 0] - y) / 1.402):
        h, w = c.shape
        if layout != '444': c = np.pad(c, ((0, 0), (0, w & 1)), 'edge'); c = (c[:, ::2] + c[:, 1::2]) / 2
        if layout == '420': c = np.pad(c, ((0, h & 1), (0, 0)), 'edge'); c = (c[::2] + c[1::2]) / 2
        result.append(whole((128 + 224 * c) * s))
    return result


def encode(source, layout, depth, options, superres=0, lossless=False):
    h, w = source[0].shape
    codec, config = C.c_void_p(AOM.aom_codec_av1_cx()), (C.c_uint * 4096)()
    assert AOM.aom_codec_enc_config_default(codec, config, 2) == 0  # AOM_USAGE_ALL_INTRA
    assert list(config[3:5]) == [320, 240] and list(config[16:22]) == [0, 8, 8, 0, 8, 8]
    config[2] = 2 if depth == 12 or layout == '422' else 0 if layout == '420' else 1
    config[3], config[4], config[5], config[8], config[9] = w, h, 1, depth, depth
    if superres: config[19], config[20], config[21] = 1, superres, superres
    if lossless: config[36] = 0  # Largest quantizer.
    context, flags = (C.c_byte * 4096)(), C.c_long(0x40000 if depth > 8 else 0)
    assert any(AOM.aom_codec_enc_init_ver(context, codec, config, flags, abi) == 0 for abi in range(1, 80))
    for key, value in options.items(): assert AOM.aom_codec_set_option(context, key.encode(), str(value).encode()) == 0
    kind = {'420': 0x102, '422': 0x105, '444': 0x106, 'rgb': 0x106}[layout] | (0x800 if depth > 8 else 0)
    image = AOM.aom_img_alloc(None, kind, w, h, 32)
    fields = (C.c_int * 40).from_address(image)
    assert (fields[10], fields[11]) == (w, h)
    fields[9] = depth
    for i, plane in enumerate(source):
        data = plane.astype(np.uint16 if depth > 8 else np.uint8)
        start, stride = C.c_void_p.from_address(image + 64 + 8 * i).value, C.c_int.from_address(image + 88 + 4 * i).value
        for y, row in enumerate(data): C.memmove(start + y * stride, row.tobytes(), row.nbytes)
    assert AOM.aom_codec_encode(context, C.c_void_p(image), C.c_int64(0), C.c_ulong(1), C.c_long(0)) == 0
    result, step = b'', C.c_void_p(None)
    for packet in iter(lambda: AOM.aom_codec_get_cx_data(context, C.byref(step)), None):
        if C.c_int.from_address(packet).value == 0:
            result += C.string_at(C.c_void_p.from_address(packet + 8).value, C.c_size_t.from_address(packet + 16).value)
    AOM.aom_codec_destroy(context)
    return result


def encode_gray(samples, depth, full, crf=8):
    h, w = samples.shape
    frame = av.VideoFrame(w, h, 'gray' if depth == 8 else f'gray{depth}le')
    plane = frame.planes[0]
    padded = np.zeros((h, plane.line_size // (1 if depth == 8 else 2)), np.uint8 if depth == 8 else np.uint16)
    padded[:, :w] = samples
    plane.update(padded.tobytes())
    encoder = av.CodecContext.create('libaom-av1', 'w')
    encoder.width, encoder.height, encoder.pix_fmt, encoder.framerate = w, h, frame.format.name, 1
    encoder.color_range = frame.color_range = 2 if full else 1
    encoder.options = {'still-picture': '1', 'cpu-used': '4', 'crf': str(crf), 'usage': 'allintra'}
    return b''.join(bytes(p) for p in encoder.encode(frame) + encoder.encode(None))


def sequence_header(payload):
    p = 0
    while True:
        kind, size, shift, q = payload[p] >> 3 & 15, 0, 0, p + 1
        while True:
            size |= (payload[q] & 127) << shift; shift += 7; q += 1
            if payload[q - 1] < 128: break
        if kind == 1: return payload[q:q + size]
        p = q + size


def container(items, w, h, layout, depth, matrix, full):
    box = lambda kind, body: struct.pack('>I', 8 + len(body)) + kind + body
    full_box = lambda kind, body, flags=0: box(kind, struct.pack('>I', flags) + body)
    properties, links = [], []
    for index, (payload, gray) in enumerate(items):
        bits = ''.join(f'{b:08b}' for b in sequence_header(payload)[:4])
        assert bits[3:5] == '11'  # Still picture with the reduced header.
        form = (64 if depth > 8 else 0) | (32 if depth == 12 else 0) | (16 if gray else 0) | (12 if gray else {'420': 12, '422': 8}.get(layout, 0))
        channels = 1 if gray else 3
        last = full_box(b'auxC', b'urn:mpeg:mpegB:cicp:systems:auxiliary:alpha\0') if index else \
            box(b'colr', b'nclx' + struct.pack('>HHHB', 1, 13, matrix, 128 if full else 0))
        mine = [full_box(b'ispe', struct.pack('>II', w, h)), full_box(b'pixi', bytes([channels] + [depth] * channels)),
                box(b'av1C', bytes([0x81, int(bits[:3], 2) << 5 | int(bits[5:10], 2), form, 0])), last]
        properties += mine
        links.append(bytes(4 * index + k + 1 | (128 if k == 2 or index and k == 3 else 0) for k in range(4)))

    def meta(offset):
        location = b'\x44\0' + struct.pack('>H', len(items))
        for index, (payload, _) in enumerate(items):
            location += struct.pack('>HHHII', index + 1, 0, 1, offset, len(payload)); offset += len(payload)
        entries = b''.join(full_box(b'infe', struct.pack('>HH', i + 1, 0) + b'av01\0', 2 << 24) for i in range(len(items)))
        association = struct.pack('>I', len(items)) + b''.join(struct.pack('>HB', i + 1, 4) + l for i, l in enumerate(links))
        return full_box(b'meta', full_box(b'hdlr', b'\0\0\0\0pict' + bytes(13)) + full_box(b'pitm', b'\0\1') + full_box(b'iloc', location) +
            full_box(b'iinf', struct.pack('>H', len(items)) + entries) +
            (full_box(b'iref', box(b'auxl', struct.pack('>HHH', 2, 1, 1))) if len(items) > 1 else b'') +
            box(b'iprp', box(b'ipco', b''.join(properties)) + full_box(b'ipma', association)))

    head = box(b'ftyp', b'avif\0\0\0\0avifmif1miaf')
    return head + meta(len(head) + len(meta(0)) + 8) + box(b'mdat', b''.join(payload for payload, _ in items))


def decode(payload, name):
    decoder = av.CodecContext.create(name, 'r')
    frame = (decoder.decode(av.Packet(payload)) + decoder.decode(None))[0]
    kind = np.uint8 if frame.format.components[0].bits == 8 else np.uint16
    return [np.frombuffer(p, kind).reshape(p.height, -1)[:, :p.width].astype('<u2').tobytes() for p in frame.planes]


def main():
    FILES.mkdir(exist_ok=True)
    photo, screen = {'cpu-used': 2, 'cq-level': 18}, {'cpu-used': 2, 'cq-level': 12, 'tune-content': 'screen'}
    cases = [  # name, width, height, layout, depth, alpha, options, superres, lossless
        ('444-8-alpha', 75, 53, '444', 8, True, photo, 0, False), ('444-10-screen', 75, 53, '444', 10, False, screen, 0, False),
        ('444-12-alpha', 75, 53, '444', 12, True, photo, 0, False), ('444-12-superres', 149, 53, '444', 12, False, photo, 13, False),
        ('422-8', 75, 53, '422', 8, False, photo, 0, False), ('422-12-screen', 75, 53, '422', 12, False, screen, 0, False),
        ('420-12-alpha', 75, 53, '420', 12, True, photo, 0, False), ('rgb-12-lossless', 45, 31, 'rgb', 12, False, {'cpu-used': 2}, 0, True),
        ('gray-12', 75, 53, 'gray', 12, False, None, 0, False)]
    expected = {}
    for name, w, h, layout, depth, alpha, options, superres, lossless in cases:
        art = picture(w, h, options is screen)
        if layout == 'gray': source, items = None, [(encode_gray(planes(art, '444', depth)[0], depth, False), True)]
        else: source = planes(art, layout, depth); items = [(encode(source, layout, depth, options, superres, lossless), False)]
        if alpha:
            y, x = np.mgrid[0:h, 0:w]
            items.append((encode_gray(np.floor(np.clip((x + y) / (w + h) * 1.2 - .1, 0, 1) * ((1 << depth) - 1) + .5), depth, True), True))
        decoded = [decode(payload, 'libdav1d') for payload, _ in items]
        assert decoded == [decode(payload, 'libaom-av1') for payload, _ in items], name
        if lossless: assert decoded[0] == [p.astype('<u2').tobytes() for p in source]
        (FILES / f'avif-{name}.avif').write_bytes(container(items, w, h, layout, depth, 0 if layout == 'rgb' else 6, layout == 'rgb'))
        expected[name] = [[base64.b64encode(p).decode() for p in item] for item in decoded]
    body = json.dumps(expected, separators=(',', ':'), sort_keys=True).encode()
    (HERE / 'chroma-depth-reference.json.gz').write_bytes(gzip.compress(body, mtime=0))


if __name__ == '__main__': main()
