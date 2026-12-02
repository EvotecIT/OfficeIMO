"""Read and construct the narrow PAX/ustar records used by the sparse experiment."""

import re
import tarfile

BLOCK = 512


def padded(length):
    return (length + BLOCK - 1) // BLOCK * BLOCK


def pad(data):
    return data + bytes(padded(len(data)) - len(data))


def header(name, kind, size):
    info = tarfile.TarInfo(name)
    info.type, info.size, info.mode = kind, size, 0o644
    return info.tobuf(format=tarfile.USTAR_FORMAT)


def record(name, kind, data, size=None):
    return header(name, kind, len(data) if size is None else size) + pad(data)


def pax_record(key, value):
    body = (key + '=' + str(value) + '\n').encode('utf-8')
    length = len(body) + 2
    while True:
        candidate = str(length).encode('ascii') + b' ' + body
        if length == len(candidate):
            return candidate
        length = len(candidate)


def pax_records(values):
    return b''.join(pax_record(key, value) for key, value in values)


def read_pax(data):
    start = 0
    values = []
    while start < len(data):
        split = data.index(b' ', start)
        digits = data[start:split]
        assert digits.isdigit()
        length = int(digits)
        end = start + length
        assert split + 2 < end <= len(data) and data[end - 1:end] == b'\n'
        keyword, value = data[split + 1:end - 1].decode('utf-8').split('=', 1)
        values.append((keyword, value))
        start = end
    assert start == len(data)
    return values


def octal(field):
    value = field.rstrip(b'\x00 ').lstrip(b' ')
    assert value == b'' or re.fullmatch(b'[0-7]+', value)
    return int(value or b'0', 8)


def get_name(block):
    name = block[:100].split(b'\x00', 1)[0]
    prefix = block[345:500].split(b'\x00', 1)[0]
    return (prefix + b'/' + name if prefix else name).decode('utf-8')


def header_sum(block):
    return sum(block[:148]) + 8 * 32 + sum(block[156:])


def headers(raw, *, use_pax_size=True):
    """Walk canonical test TAR records. Yield raw PAX order before resolving any scalar keys."""
    start = 0
    pending = []
    while start + BLOCK <= len(raw):
        block = raw[start:start + BLOCK]
        if not any(block):
            assert raw[start:start + 2 * BLOCK] == bytes(2 * BLOCK)
            return
        assert octal(block[148:156]) == header_sum(block)
        kind = block[156:157]
        physical = octal(block[124:136])
        size = int(dict(pending).get('size', physical)) if use_pax_size and kind in (b'0', b'\0') else physical
        if size < 0:
            raise ValueError("A TAR fixture has a negative effective body size")
        body = start + BLOCK
        assert body + padded(size) <= len(raw)
        entry = dict(offset=start, name=get_name(block), type=kind, physical=physical,
                     stored=size, body=raw[body:body + size], pax=pending)
        if kind == b'x':
            pending = read_pax(entry['body'])
            entry['pax'] = pending
        else:
            pending = []
        yield entry
        start = body + padded(size)
    raise AssertionError('No two-block TAR end marker')


def normalize_producer(raw):
    """Replace a single producer's PID in its native GNU sparse fallback names with zero."""
    result = bytearray(raw)
    producer_pid = None
    for entry in headers(raw):
        if ('GNU.sparse.name' not in dict(entry['pax'])) or entry['type'] != b'0':
            continue
        offset = entry['offset']
        block = bytearray(result[offset:offset + BLOCK])
        old = block[:100].split(b'\0', 1)[0]
        markers = list(re.finditer(rb'(?:^|/)GNUSparseFile\.([0-9]+)(?=/)', old))
        if len(markers) != 1 or markers[0][1].startswith(b'0'):
            raise ValueError('Expected one GNU sparse fallback name with a positive producer PID')
        pid = markers[0][1]
        if producer_pid is None:
            producer_pid = pid
        elif producer_pid != pid:
            raise ValueError('Expected the same producer PID in all GNU sparse fallback names')
        start, end = markers[0].span(1)
        name = old[:start] + b'0' + old[end:]
        block[:100] = name.ljust(100, b'\x00')
        block[148:156] = f'{header_sum(block):06o}'.encode() + b'\x00 '
        result[offset:offset + BLOCK] = block
    return bytes(result)


def body_map(regions):
    words = [len(regions)] + [word for region in regions for word in region]
    return ''.join(f'{word}\n' for word in words).encode('ascii')


def sparse_records(version, logical, regions, packed, *, real_name='docs/probe.bin', stored_name=None,
                   header_size=None, properties=None, map_bytes=None, map_pad_byte=0,
                   extra_pax=(), typeflag=b'0'):
    if properties is None:
        if version == '0.0':
            m = [('GNU.sparse.size', logical), ('GNU.sparse.numblocks', len(regions))]
            for offset, size in regions:
                m.extend((('GNU.sparse.offset', offset), ('GNU.sparse.numbytes', size)))
        elif version == '0.1':
            string_map = ','.join(str(word) for region in regions for word in region)
            m = [('GNU.sparse.size', logical), ('GNU.sparse.numblocks', len(regions)),
                 ('GNU.sparse.name', real_name), ('GNU.sparse.map', string_map)]
        elif version == '1.0':
            m = [('GNU.sparse.major', 1), ('GNU.sparse.minor', 0), ('GNU.sparse.name', real_name),
                 ('GNU.sparse.realsize', logical)]
        else:
            raise AssertionError(version)
    else:
        m = list(properties)
    if version == '1.0':
        map_data = body_map(regions) if map_bytes is None else map_bytes
        padding = bytearray(padded(len(map_data)) - len(map_data))
        if map_pad_byte:
            padding[0] = map_pad_byte
        packed = map_data + padding + packed
    name = stored_name or (real_name if version == '0.0' else 'docs/GNUSparseFile.0/probe.bin')
    return (record('docs/PaxHeaders/probe.bin', b'x', pax_records([*m, *extra_pax]))
            + record(name, typeflag, packed, header_size))


def archive(entries):
    return b''.join(entries) + bytes(2 * BLOCK)


def decode_map(entry):
    records = entry['pax']
    props = dict(records)
    if 'GNU.sparse.major' in props:
        assert props['GNU.sparse.major'] == '1' and props['GNU.sparse.minor'] == '0'
        logical = int(props['GNU.sparse.realsize'])
        position = 0
        words = []

        def line():
            nonlocal position
            end = entry['body'].index(b'\n', position)
            value = entry['body'][position:end]
            assert value.isdigit()
            position = end + 1
            return int(value)

        count = line()
        for _ in range(count):
            words.extend((line(), line()))
        boundary = padded(position)
        assert entry['body'][position:boundary] == bytes(boundary - position)
        version = '1.0'
    else:
        logical = int(props['GNU.sparse.size'])
        count = int(props['GNU.sparse.numblocks'])
        position = boundary = 0
        if 'GNU.sparse.map' in props:
            sparse_map = props['GNU.sparse.map']
            words = list(map(int, sparse_map.split(','))) if sparse_map else []
            version = '0.1'
        else:
            fields = [(key, int(value)) for key, value in records if key in ('GNU.sparse.offset', 'GNU.sparse.numbytes')]
            assert [key for key, _ in fields] == ['GNU.sparse.offset', 'GNU.sparse.numbytes'] * count
            words = [value for _, value in fields]
            version = '0.0'
    assert len(words) == 2 * count
    return dict(version=version, logical=logical, map_length=position, map_padded=boundary,
                regions=list(zip(words[::2], words[1::2])), logical_name=props.get('GNU.sparse.name', props.get('path', entry['name'])))


def reconstruct(entry, decoded):
    plain = bytearray(decoded['logical'])
    start = decoded['map_padded']
    previous_end = 0
    for offset, size in decoded['regions']:
        assert previous_end <= offset <= decoded['logical'] and 0 <= size <= decoded['logical'] - offset
        payload = entry['body'][start:start + size]
        assert len(payload) == size
        plain[offset:offset + size] = payload
        previous_end = offset + size
        start += size
    assert start == entry['stored']
    return plain
