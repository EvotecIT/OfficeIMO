"""Replay synthetic [MS-CAB] cabinet-set evidence. Python 3.10+."""
import argparse
from hashlib import sha256, shake_256
import json
import os
from pathlib import Path
import struct
import subprocess
import time
import zlib

from cab_structure import cabinet, checksum


def source_payload(name, size):
    return shake_256(name.encode('ascii')).digest(size)


COMMON = b''.join(shake_256(b'cab set %03d' % i).digest(24576) * 2 for i in range(6))


def spanning(size):
    return {'start.bin': b'BEGIN' * 60, 'spanning.bin': COMMON[:size], 'tail.bin': b'TAIL' * 321}


def members(*pairs):
    return {name: source_payload(name, size) for name, size in pairs}


# The first three cases qualify the codecs. The remaining cases isolate cabinet
# links, folder and member identities, block boundaries, and optional headers.
CASES = {
    'store': ('STORE', 64000, spanning(172000), ['start.bin', 'spanning.bin', '.New Folder', 'tail.bin'], 0),
    'mszip': ('MSZIP', 70000, spanning(245900), ['start.bin', 'spanning.bin', '.New Folder', 'tail.bin'], 0),
    'lzx': ('LZX', 62000, spanning(245900), ['start.bin', 'spanning.bin', '.New Folder', 'tail.bin'], 0),
    'tiny': ('STORE', 11000, members(('one.bin', 25000)), ['one.bin'], 0),
    'dense': ('STORE', 30000,
              members(('meta.bin', 500), ('before.bin', 20000), ('cross.bin', 15000),
                      ('later.bin', 10000), ('tail.bin', 700)),
              ['meta.bin', 'before.bin', 'cross.bin', 'later.bin', '.New Folder', 'tail.bin'], 0),
    'linked': ('STORE', 64000, members(('a.bin', 800), ('b.bin', 888), ('c.bin', 980)),
               ['a.bin', '.New Cabinet', 'b.bin', '.New Cabinet', 'c.bin'], 0),
    'bothfolders': ('STORE', 64000, members(('a.bin', 70000), ('b.bin', 66000), ('c.bin', 1000)),
                    ['a.bin', '.New Folder', 'b.bin', '.New Folder', 'c.bin'], 0),
    'zero_residual': ('STORE', 32861, members(('one.bin', 50000)), ['one.bin'], 0),
    'aligned': ('STORE', 32869, members(('one.bin', 50000)), ['one.bin'], 0),
    'reserve': ('STORE', 64000, members(('one.bin', 80000)), ['one.bin'], 3),
}
PART_COUNTS = dict(store=3, mszip=2, lzx=3, tiny=3, dense=2, linked=3, bothfolders=3, aligned=2, zero_residual=2, reserve=2)


def sha(data):
    return sha256(data).hexdigest()


def generate(root):
    tool = Path(os.environ['SystemRoot']) / 'System32' / 'makecab.exe'
    if sha(tool.read_bytes()) != '070a98b4f7c03f99048a10f490d5916a9a98417e0d0de2c414c76b3dd00cb35e':
        raise ValueError('MakeCab does not match the pinned independent executable')
    root.mkdir()
    # MakeCab records DOS local time, so use the same local wall time on each host.
    timestamp = time.mktime((2020, 1, 1, 0, 0, 0, 0, 0, -1))
    for case, (codec, maximum, expected, statements, reserve) in CASES.items():
        folder = root / case
        folder.mkdir()
        for name, payload in expected.items():
            path = folder / name
            path.write_bytes(payload)
            os.utime(path, (timestamp, timestamp))
        directives = [
            '.OPTION EXPLICIT', '.Set CabinetNameTemplate=part*.cab', '.Set DiskDirectoryTemplate=.',
            f'.Set MaxCabinetSize={maximum}', f'.Set MaxDiskSize={maximum}', '.Set ClusterSize=1',
            '.Set Cabinet=on', f'.Set Compress={"off" if codec == "STORE" else "on"}',
            f'.Set CompressionType={"MSZIP" if codec == "STORE" else codec}',
            '.Set CompressionMemory=15', '.Set FolderSizeThreshold=0',
            '.Set InfFileName=fixture.inf', '.Set RptFileName=fixture.rpt',
        ]
        if reserve:
            directives.extend(f'.Set ReservePer{field}Size={reserve}' for field in ('Cabinet', 'Folder', 'DataBlock'))
        (folder / 'fixture.ddf').write_text('\n'.join(directives + statements) + '\n', encoding='ascii')
        with (folder / 'makecab.log').open('wb') as log:
            subprocess.run([tool, '/F', 'fixture.ddf'], cwd=folder, stdout=log,
                           stderr=subprocess.STDOUT, check=True, timeout=60)


def read_case(root, case):
    folder = root / case
    paths = sorted(folder.glob('*.cab'))
    required = [f'part{i + 1}.cab' for i in range(PART_COUNTS[case])]
    if [path.name for path in paths] != required:
        raise ValueError(f'{case}: expected {required}, got {paths}')
    archives = {path.name: path.read_bytes() for path in paths}
    return archives, [cabinet(path) for path in paths]


def payload(archives, volume, folder, frame):
    data = archives[volume['name']]
    start = frame['offset'] + 8 + volume['reserves'][2]
    return data[start:start + frame['packed']]


def check_mszip(archives, volumes):
    """Use zlib only as an independent decoder for the MSZIP dictionary observation."""
    history = b''
    expected = b''.join(spanning(245900)[name] for name in ('start.bin', 'spanning.bin'))
    pending = b''
    needs_dictionary = []
    output = bytearray()
    for volume in volumes:
        for index, frame in enumerate(volume['folders'][0]['blocks']):
            pending += payload(archives, volume, volume['folders'][0], frame)
            if frame['expanded'] == 0:
                continue
            if pending[:2] != b'CK':
                raise ValueError('joined MSZIP frame lacks its CK signature')
            try:
                zlib.decompress(pending[2:], wbits=-15)
            except zlib.error:
                needs_dictionary.append([volume['index'], index])
            decoder = zlib.decompressobj(wbits=-15, zdict=history) if history else zlib.decompressobj(wbits=-15)
            decoded = decoder.decompress(pending[2:]) + decoder.flush()
            if len(decoded) != frame['expanded'] or not decoder.eof or decoder.unused_data:
                raise ValueError('MSZIP raw block size/termination mismatch')
            output.extend(decoded)
            history = (history + decoded)[-32768:]
            pending = b''
    if pending or output != expected or [1, 0] not in needs_dictionary:
        raise ValueError('MSZIP output or seam dictionary observation changed')
    return {'framesRequiringDictionary': needs_dictionary, 'expandedSha256': sha(output)}


def describe(root):
    results = {}
    for case, (_, _, expected, _, _) in CASES.items():
        archives, volumes = read_case(root, case)
        for volume in volumes:
            for folder in volume['folders']:
                for frame in folder['blocks']:
                    if frame['checksum'] not in ('00000000', frame['computed']):
                        raise ValueError(f'{case} {volume["name"]}: physical frame checksum mismatch')
        result = dict(archives={name: sha(data) for name, data in archives.items()},
                      expected={name: dict(size=len(data), sha256=sha(data)) for name, data in expected.items()},
                      volumes=volumes)
        if case == 'mszip':
            result['zlibProof'] = check_mszip(archives, volumes)
        results[case] = result
    return results


def replace(archives, name, offset, change):
    result = dict(archives)
    target = bytearray(result[name])
    target[offset:offset + len(change)] = change
    result[name] = bytes(target)
    return result


def controls(root):
    archives, volumes = read_case(root, 'store')
    first = volumes[0]['folders'][0]['blocks'][-1]
    residual = volumes[1]['folders'][0]['blocks'][0]
    third = volumes[2]['folders'][0]['blocks'][-1]
    following_file = volumes[1]['files'][0]['recordOffset']
    yield 'missing_middle', {n: b for n, b in archives.items() if n != 'part2.cab'}, 'store'
    yield 'wrong_set', replace(archives, 'part2.cab', 32, struct.pack('<H', volumes[1]['setId'] ^ 1)), 'store'
    yield 'wrong_index', replace(archives, 'part2.cab', 34, struct.pack('<H', 2)), 'store'
    yield 'dangling_final', {n: b for n, b in archives.items() if n != 'part3.cab'}, 'store'
    yield 'broken_first_fragment_checksum', replace(archives, 'part1.cab', first['offset'], b'\x11'), 'store'
    yield 'broken_residual_checksum', replace(archives, 'part2.cab', residual['offset'], b'\x11'), 'store'
    yield 'broken_final_frame_checksum', replace(archives, 'part3.cab', third['offset'], b'\x11'), 'store'
    yield 'mismatched_continuation_name', replace(archives, 'part2.cab', following_file + 16, b'x'), 'store'
    yield 'mismatched_continuation_size', replace(archives, 'part2.cab', following_file, struct.pack('<I', 172001)), 'store'
    yield 'mismatched_continuation_offset', replace(archives, 'part2.cab', following_file + 4, struct.pack('<I', 301)), 'store'
    yield 'mismatched_continuation_codec', replace(archives, 'part2.cab', volumes[1]['folders'][0]['recordOffset'] + 6, b'\x01'), 'store'
    yield 'missing_fragment_checksum', replace(archives, 'part1.cab', first['offset'], bytes(4)), 'store'

    archives, volumes = read_case(root, 'reserve')
    frame = volumes[0]['folders'][0]['blocks'][-1]
    offset = frame['offset']
    raw = archives['part1.cab']
    header = raw[offset + 4:offset + 8] + b'\x11\x22\x33'
    value = checksum(header) ^ checksum(payload(archives, volumes[0], volumes[0]['folders'][0], frame))
    yield 'valid_nonzero_reserve', replace(archives, 'part1.cab', offset, struct.pack('<I', value) + header), 'reserve'
    yield 'invalid_nonzero_reserve', replace(archives, 'part1.cab', offset + 8, b'\x11\x22\x33'), 'reserve'


def run_fdi(root):
    from fdi_oracle import replay
    dll = Path(os.environ['SystemRoot']) / 'System32' / 'cabinet.dll'
    if sha(dll.read_bytes()) != '61b200e5cfd4de76bee0e96ff52ec1bfa1ec821bd965baf23569f21a5b5117c8':
        raise ValueError('Cabinet.dll does not match the pinned independent executable')
    results = {}
    for case, (_, _, expected, _, _) in CASES.items():
        archives, _ = read_case(root, case)
        result, output = replay(archives, expected)
        result.update(outputs={name: sha(data) for name, data in output.items()}, exact=output == expected)
        if case == 'tiny':
            if result['ok'] or result['error'][0] != 7:
                raise ValueError(f'FDI control tiny changed: {result}')
        elif not result['ok'] or not result['exact']:
            raise ValueError(f'FDI failed on {case}: {result}')
        results[case] = result

    exact_controls = {'mismatched_continuation_name', 'mismatched_continuation_offset',
                      'mismatched_continuation_size', 'missing_fragment_checksum', 'valid_nonzero_reserve'}
    for control, archives, source in controls(root):
        expected = CASES[source][2]
        result, output = replay(archives, expected)
        result.update(outputs={name: sha(data) for name, data in output.items()}, exact=output == expected,
                      archives={name: sha(data) for name, data in archives.items()})
        if result['ok'] != (control in exact_controls) or result['exact'] != (control in exact_controls):
            raise ValueError(f'FDI control {control} changed: {result}')
        results[control] = result
    return results


def run_cabextract(root, tool, output):
    import re
    if not tool.is_file() or sha(tool.read_bytes()) != 'e27a264a4e6b3687aeacdaacb5874e9b59dc1aa2bc7e6c2145d48ea3edf8be6e':
        raise ValueError('cabextract does not match the pinned independent executable')
    # Check the library resolved for the executable under the exact same environment.
    resolved = subprocess.run(['ldd', tool], capture_output=True, check=True, text=True, timeout=10)
    matches = re.findall(r'^\s*libmspack\.so\.0\s+=>\s+(\S+)', resolved.stdout, flags=re.MULTILINE)
    if len(matches) != 1 or sha(Path(matches[0]).resolve().read_bytes()) != (
            '58d0488d261f679de65b85f6ecf28b8ee80a161a01993104c58d9eb0f79553f6'):
        raise ValueError('libmspack does not match the pinned independent library')
    output.mkdir()
    results = {}
    for case, (_, _, expected, _, _) in CASES.items():
        destination = output / case
        destination.mkdir()
        process = subprocess.run([tool, '-d', destination, root / case / 'part1.cab'],
                                 capture_output=True, timeout=30)
        observed = {path.name: path.read_bytes() for path in destination.iterdir()}
        exact = expected == observed
        if case == 'aligned':
            if process.returncode != 1 or exact or b'cabinet set is incomplete' not in process.stderr:
                raise ValueError(f'cabextract aligned seam control changed: {process.stderr!r}')
        elif process.returncode or not exact:
            raise ValueError(f'cabextract {case}, exit {process.returncode}, stderr={process.stderr!r}')
        results[case] = dict(exit=process.returncode, exact=exact,
                             outputs={name: sha(data) for name, data in observed.items()})
    return results


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='operation', required=True)
    for operation in ('generate', 'structure', 'fdi', 'cabextract'):
        command = commands.add_parser(operation)
        command.add_argument('fixtures', type=Path)
        if operation != 'generate':
            command.add_argument('report', type=Path)
        if operation == 'cabextract':
            command.add_argument('exe', type=Path)
            command.add_argument('output', type=Path)
    args = parser.parse_args()
    root = args.fixtures.resolve()
    if args.operation == 'generate':
        generate(root)
    else:
        if args.operation == 'fdi':
            report = run_fdi(root)
        elif args.operation == 'cabextract':
            report = run_cabextract(root, args.exe.resolve(), args.output.resolve())
        else:
            report = describe(root)
        with args.report.open('x', encoding='utf-8', newline='\n') as stream:
            stream.write(json.dumps(report, indent=2, sort_keys=True) + '\n')
