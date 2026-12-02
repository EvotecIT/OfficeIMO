"""Check fixture bytes and replay independent CLI observations from Windows."""

import argparse
import hashlib
import json
import os
import pathlib
import re
import struct
import subprocess

ROOT = pathlib.Path(__file__).resolve().parent
BSD = pathlib.Path(os.environ['SystemRoot']) / 'System32/tar.exe'
WSL = ['wsl.exe', '--distribution', 'Ubuntu', '--']
SOURCE_PAYLOADS = {'d/ab': b'A\x00B', 'empty': b'', 'even': b'EF',
                   'wide': bytes(range(256)) * 256 + b'END'}
SMALL_RECORDS = (
    (0, b'd', b'', 0o040777, 0, 2),
    (28, b'd/ab', b'A\x00B', 0o100777, 1, 2),
    (64, b'empty', b'', 0o100777, 2, 1),
    (96, b'even', b'EF', 0o100777, 3, 1),
    (130, b'sym', b'd/ab', 0o120777, 4, 1),
    (164, b'oddlink', b'empty', 0o120777, 5, 1),
    (204, b'hard', b'A\x00B', 0o100777, 1, 2),
)


def run(args):
    return subprocess.run(args, capture_output=True, check=False, timeout=15,
                          env=os.environ | {'LC_ALL': 'C', 'TZ': 'UTC'})


def observation(result):
    return {'exit': result.returncode, 'stdout': result.stdout.decode('utf-8', 'backslashreplace'),
            'stderr': result.stderr.decode('utf-8', 'backslashreplace')}


def portable_extraction(result):
    # GNU cpio prefixes some diagnostics with the executable's absolute path.
    diagnostic = re.sub(r'(?m)^[^:\n]+(/oracles/gnu/usr/bin/cpio):',
                        r'\1:', result['stderr'])
    return {**result, 'stderr': diagnostic}


def sha(data):
    return hashlib.sha256(data).hexdigest()


def check_producers():
    for suffix in ('le', 'be'):
        order = '<' if suffix == 'le' else '>'
        for extension, records, trailer_at, block_size in (
            ('', SMALL_RECORDS, 240, 512),
            ('-wide', ((0, b'wide', SOURCE_PAYLOADS['wide'], 0o100777, 0, 1),), 65572, 66048),
        ):
            archive = ROOT / f'fixtures/gnu-bin-{suffix}{extension}.cpio'
            raw = archive.read_bytes()
            assert len(raw) == block_size, archive
            for at, name, data, mode, ino, links in records:
                assert struct.unpack_from(order + '13H', raw, at) == (
                    0o070707, 0, ino, mode, 0, 0, links, 0, 0x1234, 0x5678, len(name) + 1,
                    len(data) >> 16, len(data) & 0xFFFF,
                ), (archive, name, 'header')
                name_at = at + 26
                body_at = name_at + len(name) + 1 + (len(name) + 1) % 2
                assert raw[name_at:body_at] == name + bytes(1 + (len(name) + 1) % 2), (archive, name, 'name')
                assert raw[body_at:body_at + len(data)] == data, (archive, name, 'body')
                if len(data) % 2:
                    assert raw[body_at + len(data)] == 0, (archive, name, 'data pad')
            assert struct.unpack_from(order + '13H', raw, trailer_at) == (
                0o070707, 0, 0, 0, 0, 0, 1, 0, 0, 0, 11, 0, 0,
            ), (archive, 'trailer header')
            assert raw[trailer_at + 26:trailer_at + 38] == b'TRAILER!!!\x00\x00', (archive, 'trailer name')
            assert raw[trailer_at + 38:] == bytes(block_size - trailer_at - 38), (archive, 'transport padding')
            for name in ('wide',) if extension else ('d/ab', 'empty', 'even'):
                result = run([BSD, '-xOf', archive, name])
                assert result.returncode == 0 and result.stdout == SOURCE_PAYLOADS[name], (archive, name, observation(result))


parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--record', action='store_true', help='record current fixture hashes and exact oracle output')
args = parser.parse_args()
if not __debug__:
    raise RuntimeError('Run the replay without Python optimization so evidence assertions are enabled')
location = run([*WSL, 'wslpath', '-a', '-u', ROOT.as_posix()])
if location.returncode != 0:
    raise RuntimeError(observation(location))
WSL_ROOT = location.stdout.decode('utf-8').strip()
GNU = [*WSL, 'env', 'LC_ALL=C', 'TZ=UTC', WSL_ROOT + '/oracles/gnu/usr/bin/cpio']
archives = sorted([*ROOT.glob('fixtures/*.cpio'), *ROOT.glob('controls/*.cpio')])
assert len(archives) == 35, len(archives)
manifest = {}
listings = {}
for archive in archives:
    rel = archive.relative_to(ROOT).as_posix()
    raw = archive.read_bytes()
    item = {'length': len(raw), 'sha256': sha(raw)}
    if rel.startswith('controls/'):
        item['hex'] = raw.hex()
    manifest[rel] = item
    listings[rel] = {
        'gnu_cpio': observation(run([*GNU, '--quiet', '-itvn', '-F', WSL_ROOT + '/' + rel])),
        'windows_bsdtar': observation(run([BSD, '-tvf', archive])),
    }

check_producers()
for name, digest, bsd_status, bsd_names in (
    ('duplicate-member-nul.cpio', '8282870fdfe0481c84c7b0e02c41d426704e171d649b9a3b8f7a99f13d8e2b68', 0, [b'ab']),
    ('duplicate-terminal-nul.cpio', '5d54d1240829c39ecf5704f20efc9fa56bec6ffd2171aeaf996a793244f2793f', 1, [b'ab', b'TRAILER!!!']),
):
    path = ROOT / 'supplemental' / name
    assert sha(path.read_bytes()) == digest, name
    gnu = run([*GNU, '--quiet', '-it', '-F', WSL_ROOT + '/supplemental/' + name])
    bsd = run([BSD, '-tf', path])
    assert gnu.returncode == 0 and gnu.stdout.splitlines() == [b'ab'], (name, observation(gnu))
    assert bsd.returncode == bsd_status and bsd.stdout.splitlines() == bsd_names, (name, observation(bsd))
print('Validated two supplemental terminal-name controls.')
extracted = run(['wsl.exe', '--distribution', 'Ubuntu', '--', 'python3', WSL_ROOT + '/observe_extract.py'])
assert extracted.returncode == 0, observation(extracted)
extraction = json.loads(extracted.stdout)
for reader, results in extraction.items():
    for order in ('le', 'be'):
        rel = f'fixtures/gnu-bin-{order}.cpio'
        outcome = results[rel]
        assert outcome['exit'] == 0 and outcome['hardlink_groups'] == [['d/ab', 'hard']], (reader, outcome)
        assert outcome['entries']['d'] == {'type': 'directory'}, (reader, outcome)
        assert outcome['entries']['d/ab']['hex'] == outcome['entries']['hard']['hex'] == '410042', (reader, outcome)
        assert outcome['entries']['empty']['length'] == 0 and outcome['entries']['even']['hex'] == '4546', (reader, outcome)
        assert outcome['entries']['sym']['target'] == 'd/ab' and outcome['entries']['oddlink']['target'] == 'empty', (reader, outcome)
        assert outcome['entries']['d/ab']['mtime'] == 0x12345678, (reader, outcome)
        wide = results[f'fixtures/gnu-bin-{order}-wide.cpio']
        assert wide['exit'] == 0 and wide['entries']['wide']['sha256'] == sha(SOURCE_PAYLOADS['wide']), (reader, wide)
    assert results['controls/mtime-upper-bit-le.cpio']['entries']['ab']['mtime'] == 0x80000000, reader
    assert results['controls/mtime-upper-bit-be.cpio']['entries']['ab']['mtime'] == 0xFFFFFFFF, reader
for order in ('le', 'be'):
    listing = listings[f'fixtures/gnu-bin-{order}.cpio']['windows_bsdtar']
    actual = [line.split(maxsplit=8)[8] for line in listing['stdout'].splitlines()]
    assert listing['exit'] == 0 and actual == [
        'd', 'd/ab', 'empty', 'even', 'sym -> d/ab', 'oddlink -> empty', 'hard link to d/ab',
    ], listing
nonzero_pad = run([BSD, '-xOf', ROOT / 'controls/nonzero-record-padding.cpio', 'ab'])
assert nonzero_pad.returncode == 0 and nonzero_pad.stdout == b'XYZ', observation(nonzero_pad)

linux_bsd_version = run(['wsl.exe', '--distribution', 'Ubuntu', '--',
                         WSL_ROOT + '/oracles/bsd/usr/bin/bsdtar', '--version'])
assert linux_bsd_version.returncode == 0, observation(linux_bsd_version)
oracle_results = {'versions': {'gnu_cpio': observation(run([*GNU, '--version']))['stdout'].splitlines()[0],
                               'windows_bsdtar': observation(run([BSD, '--version']))['stdout'].strip(),
                               'linux_bsdtar': observation(linux_bsd_version)['stdout'].strip()},
                  'listings': listings, 'extraction': extraction}
manifest_file = ROOT / 'fixture-manifest.json'
results_file = ROOT / 'observed-oracles.json'
if args.record:
    manifest_file.write_text(json.dumps(manifest, indent=2) + '\n', encoding='utf-8')
    results_file.write_text(json.dumps(oracle_results, indent=2) + '\n', encoding='utf-8')
else:
    assert manifest == json.loads(manifest_file.read_text(encoding='utf-8')), 'Fixture bytes changed'
    expected = json.loads(results_file.read_text(encoding='utf-8'))
    assert oracle_results['versions'] == expected['versions'], 'Oracle tool versions changed'
    for rel, expected_cases in expected['listings'].items():
        for reader, expected_result in expected_cases.items():
            found = listings[rel][reader]
            # Locale and the wall clock can change verbose listing text. Keep raw copies
            # in the recorded report and require the same exit and diagnostic presence.
            assert (found['exit'], bool(found['stderr'])) == (expected_result['exit'], bool(expected_result['stderr'])), (rel, reader, found, expected_result)
    assert extraction.keys() == expected['extraction'].keys(), 'Extraction tools changed'
    for reader, results in extraction.items():
        recorded = expected['extraction'][reader]
        assert results.keys() == recorded.keys(), (reader, 'extraction inventory')
        for fixture, outcome in results.items():
            assert portable_extraction(outcome) == portable_extraction(recorded[fixture]), (
                reader, fixture, 'extraction changed')
print(f'Validated {len(manifest)} fixture byte strings, two exact producer record layouts, '
      f'{2 * len(listings)} list invocations, and {sum(len(results) for results in extraction.values())} filesystem extraction invocations.')
