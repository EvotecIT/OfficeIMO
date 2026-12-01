"""Read [MS-CAB] records for fixture observations, without decoding members."""
from functools import reduce
from operator import xor
from pathlib import Path
from struct import unpack_from


def checksum(data):
    words_end = len(data) // 4 * 4
    return reduce(xor, (int.from_bytes(data[i:i + 4], 'little')
                        for i in range(0, words_end, 4)),
                  int.from_bytes(data[words_end:], 'big'))


def cabinet(path):
    data = path.read_bytes()
    signature, reserved1, size, reserved2, file_start, reserved3, minor, major, folder_count, file_count, flags, set_id, index = (
        unpack_from('<4sIIIIIBBHHHHH', data))
    if signature != b'MSCF' or size != len(data):
        raise ValueError(f'not a complete cabinet: {path}')
    pos = 36

    def cstring():
        nonlocal pos
        end = data.index(0, pos)
        value = data[pos:end].decode('ascii')
        pos = end + 1
        return value

    header_reserve = folder_reserve = data_reserve = 0
    if flags & 4:
        header_reserve, folder_reserve, data_reserve = unpack_from('<HBB', data, pos)
        pos += 4 + header_reserve
    previous = [cstring(), cstring()] if flags & 1 else None
    following = [cstring(), cstring()] if flags & 2 else None

    folders = []
    for _ in range(folder_count):
        start, count, codec = unpack_from('<IHH', data, pos)
        pos += 8 + folder_reserve
        blocks = []
        end = start
        for _ in range(count):
            recorded, packed, expanded = unpack_from('<IHH', data, end)
            next_block = end + 8 + data_reserve + packed
            header = data[end + 4:end + 8 + data_reserve]
            payload = data[end + 8 + data_reserve:next_block]
            if len(payload) != packed:
                raise ValueError(f'truncated block: {path}, {end}')
            blocks.append(dict(offset=end, packed=packed, expanded=expanded,
                               checksum=f'{recorded:08x}', computed=f'{checksum(header) ^ checksum(payload):08x}'))
            end = next_block
        folders.append(dict(recordOffset=pos - 8 - folder_reserve, dataOffset=start,
                            codec=f'{codec:04x}', blocks=blocks))

    pos = file_start
    files = []
    for _ in range(file_count):
        begin = pos
        length, start, folder, date, time, attributes = unpack_from('<IIHHHH', data, pos)
        pos += 16
        files.append(dict(recordOffset=begin, size=length, start=start, folder=f'{folder:04x}',
                          date=f'{date:04x}', time=f'{time:04x}', attributes=f'{attributes:04x}',
                          name=cstring()))

    return dict(name=path.name, version=f'{major}.{minor}', size=size, fileStart=file_start,
                flags=flags, reserves=[header_reserve, folder_reserve, data_reserve],
                setId=set_id, index=index, previous=previous, following=following,
                folders=folders, files=files)


if __name__ == '__main__':
    import sys
    for name in sys.argv[1:]:
        item = cabinet(Path(name))
        print({k: v for k,v in item.items() if k not in ('folders','files')})
        print([(f['name'], f['folder'], f['start'], f['size'], f['attributes']) for f in item['files']])
        for folder in item['folders']:
            print(folder['codec'], [(x['packed'], x['expanded']) for x in folder['blocks']],
                  'fail', [x for x in folder['blocks'] if x['checksum'] not in ('00000000', x['computed'])])
