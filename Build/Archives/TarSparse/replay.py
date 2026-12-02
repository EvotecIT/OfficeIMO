#!/usr/bin/env python3
"""Generate and compare GNU PAX sparse TAR 0.0, 0.1 and 1.0 evidence."""

import argparse
import errno
import hashlib
import json
import os
from pathlib import Path
import subprocess
import tempfile

from sparse_wire import archive, body_map, decode_map, headers, normalize_producer, padded, reconstruct, record, sparse_records

GNU_HASH = '3ee2c3c0b4dd9aacebfd2f0fbae44bad36348203acff78a44888dd58c05f811c'
BSD_HASH = 'a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e'
VERSIONS = ('0.0', '0.1', '1.0')
DATA = (b'ORBIT-LANE' * 410)[:4096]
TAIL = b'after the sparse member\n'
SAMPLE_SIZE = 8193
SAMPLE_RANGES = [(3, 512), (1025, 3), (SAMPLE_SIZE, 0)]
SAMPLE_STORED = DATA[:512] + b'XYZ'


def sha(data):
    return hashlib.sha256(data).hexdigest()


def oracle_environment():
    env = dict(os.environ, LC_ALL='C.UTF-8', TZ='UTC')
    env.pop('TAR_OPTIONS', None)
    env.pop('GZIP', None)
    return env


def authored_sources():
    return {
        'docs/islands.bin': (37_007, [(4096, DATA), (16_384, DATA), (24_576, bytes(4096))]),
        'docs/full.bin': (21_233, []),
        'docs/enddata.bin': (8215, [(8192, b'last 23 bytes at EOF!\n!')]),
        'docs/empty.bin': (0, []),
        'docs/dense-zero.bin': (25, [(0, bytes(25))]),
        'tail.txt': (len(TAIL), [(0, TAIL)]),
    }


def source_file(path, logical, writes):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('w+b') as data:
        data.truncate(logical)
        for offset, chunk in writes:
            data.seek(offset)
            data.write(chunk)
        data.flush()
        physical = os.fstat(data.fileno())
        try:
            extents = []
            pos = 0
            while pos < logical:
                try:
                    seek = os.lseek(data.fileno(), pos, os.SEEK_DATA)
                except OSError as error:
                    if error.errno == errno.ENXIO:
                        break
                    raise
                end = os.lseek(data.fileno(), seek, os.SEEK_HOLE)
                extents.append([seek, end - seek])
                pos = end
        except AttributeError as error:
            raise RuntimeError('Native generation requires a filesystem with SEEK_DATA and SEEK_HOLE') from error
    path.chmod(0o644)
    os.utime(path, (946684800, 946684800))
    contents = path.read_bytes()
    expected = bytearray(logical)
    for offset, chunk in writes:
        expected[offset:offset + len(chunk)] = chunk
    assert contents == expected and physical.st_size == logical
    return dict(logical=logical, disk_blocks=physical.st_blocks, seek_extents=extents, sha256=sha(contents)), bytes(expected)


def qualified_tools(gnu, bsd):
    tools = {'gnu': gnu.resolve(strict=True), 'bsd': bsd.resolve(strict=True)}
    if [sha(tools[key].read_bytes()) for key in ('gnu', 'bsd')] != [GNU_HASH, BSD_HASH]:
        raise RuntimeError('Native tool binaries differ from the qualified GNU and Windows libarchive builds')
    return tools


class Replay:
    def __init__(self, gnu, bsd, output, source_work):
        self.tools = qualified_tools(gnu, bsd)
        self.output = output.resolve()
        self.output.mkdir()
        self.fixtures = self.output / 'fixtures'
        self.fixtures.mkdir()
        self.raw = self.output / 'native-raw'
        self.raw.mkdir()
        self.source_work = source_work
        self.commands = []
        self.observations = {'tools': {name: dict(sha256=sha(path.read_bytes()), version=self.run(name, ['--version']).stdout.decode().splitlines()[0])
                                       for name, path in self.tools.items()}}
        self.native_bytes = {}

    def run(self, tool, args, *, cwd=None):
        result = subprocess.run([str(self.tools[tool]), *args], cwd=cwd or self.fixtures, env=oracle_environment(),
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30, check=False)
        self.commands.append(dict(tool=tool, args=args, exit=result.returncode, bytes=len(result.stdout),
                                  out_sha256=sha(result.stdout), stderr=result.stderr.decode(errors='replace').strip()))
        return result

    def author_native(self, source, paths, name, version, expected, *, hole_detection='seek'):
        args = ['--create', '--file=-', '--format=pax', '--sparse', f'--sparse-version={version}', f'--hole-detection={hole_detection}',
                '--mtime=@946684800', '--numeric-owner', '--owner=0', '--group=0',
                '--pax-option=exthdr.name=%d/PaxHeaders/%f,delete=atime,delete=ctime', '--', *paths]
        native = self.run('gnu', args, cwd=source)
        if native.returncode:
            raise RuntimeError((name, native.stderr))
        (self.raw / name).write_bytes(native.stdout)
        self.native_bytes[name] = sha(native.stdout)
        canonical = normalize_producer(native.stdout)
        (self.fixtures / name).write_bytes(canonical)
        self.observe_native(name, canonical, expected)
        # Independently consume the exact original native bytes as well as the normalized replay fixture.
        self.native_results(name, expected, cwd=self.raw, extract=True, record_key='raw_oracles')
        self.native_results(name, expected, extract=True)
        return canonical

    def observe_native(self, name, raw, expected):
        records = []
        for item in headers(raw):
            if item['type'] == b'x':
                continue
            fields = dict(item['pax'])
            member = {key: value for key, value in item.items() if key not in ('type', 'body')}
            if any(key.startswith('GNU.sparse.') for key in fields):
                decoded = decode_map(item)
                plain = reconstruct(item, decoded)
                member.update(decoded)
                logical_name = decoded['logical_name']
                map_bytes = item['body'][:decoded['map_length']]
                member['map_crosses_number'] = any(map_bytes[edge - 1:edge].isdigit() and map_bytes[edge:edge + 1].isdigit()
                                                   for edge in range(512, len(map_bytes), 512))
                member['stored_payload_sha256'] = sha(item['body'][decoded['map_padded']:])
            else:
                logical_name = fields.get('path', item['name'])
                plain = item['body']
            assert plain == expected[logical_name], (name, logical_name)
            member['logical_sha256'] = sha(plain)
            records.append(member)
        assert len(records) == len(expected)
        self.observations[name] = dict(sha256=sha(raw), bytes=len(raw), layout=records)

    def native_results(self, name, expected, *, cwd=None, extract=False, require_exact=True, record_key='oracles'):
        cwd = cwd or self.fixtures
        entry = self.observations.setdefault(name, {})
        results = {}
        for tool in self.tools:
            listing = self.run(tool, ['-tf', name], cwd=cwd)
            names = listing.stdout.decode(errors='replace').splitlines()
            if require_exact and (listing.returncode or names != list(expected)):
                raise RuntimeError((name, tool, listing.returncode, names, listing.stderr))
            values = {}
            for path, want in expected.items():
                output = self.run(tool, ['-xOf', name, path], cwd=cwd)
                if require_exact and (output.returncode != 0 or output.stdout != want):
                    raise RuntimeError((name, tool, path, output.returncode, sha(output.stdout), sha(want), output.stderr))
                values[path] = dict(exit=output.returncode, bytes=len(output.stdout), exact=output.stdout == want,
                                    sha256=sha(output.stdout))
            info = dict(list_exit=listing.returncode, names=names, stdout_results=values)
            if extract:
                with tempfile.TemporaryDirectory(prefix='out-', dir=cwd) as destination:
                    path = Path(destination)
                    outcome = self.run(tool, ['-xf', name, '-C', path.name], cwd=cwd)
                    restored = {str(item.relative_to(path)): item.read_bytes() for item in path.rglob('*') if item.is_file()}
                    info['disk_exit'] = outcome.returncode
                    info['disk_exact'] = restored == expected
                    info['disk_files'] = {key: dict(bytes=len(data), sha256=sha(data)) for key, data in restored.items()}
                    if require_exact and (outcome.returncode or restored != expected):
                        raise RuntimeError((name, tool, outcome.returncode, {k: len(v) for k, v in restored.items()}, outcome.stderr))
            results[tool] = info
        entry[record_key] = results

    def hand(self, name, version, logical, regions, stored, *, expected_names=('docs/probe.bin', 'tail.txt'), oracle=True,
             disk=False, logical_payload=None, **kwargs):
        data = archive([sparse_records(version, logical, regions, stored, **kwargs), record('tail.txt', b'0', TAIL)])
        (self.fixtures / name).write_bytes(data)
        expected = {}
        comparison_payload = stored if logical_payload is None else logical_payload
        for path in expected_names:
            if path == 'tail.txt':
                expected[path] = TAIL
            elif logical <= 1 << 20:
                plain = bytearray(logical)
                cursor = 0
                for offset, length in regions:
                    if 0 <= offset <= logical and 0 <= length <= logical - offset and cursor + length <= len(comparison_payload):
                        plain[offset:offset + length] = comparison_payload[cursor:cursor + length]
                    cursor += length
                expected[path] = bytes(plain)
        self.observations[name] = dict(sha256=sha(data), bytes=len(data), version=version, logical=logical, map=regions,
                                       intended_packed=len(stored), description_kwargs={k: self.describe(v) for k, v in kwargs.items()})
        if oracle:
            self.native_results(name, expected, extract=disk, require_exact=False)

    @staticmethod
    def describe(value):
        if isinstance(value, bytes):
            return dict(hex=value.hex(), bytes=len(value))
        return value

    def save(self):
        files = sorted(self.fixtures.iterdir())
        manifest = ''.join(f'{sha(path.read_bytes())}  fixtures/{path.name}\n' for path in files)
        self.output.joinpath('SHA256SUMS').write_text(manifest, encoding='utf-8', newline='\n')
        for name, value in [('observations.json', self.observations), ('commands.json', self.commands),
                            ('native-raw-sha256.json', self.native_bytes)]:
            self.output.joinpath(name).write_text(json.dumps(value, indent=2, sort_keys=True) + '\n', encoding='utf-8', newline='\n')
        print(f'{len(files)} fixture hashes, {len(self.commands)} native calls')
        print(f'Manifest SHA-256 {sha(manifest.encode())}')


def native_matrix(replay):
    with tempfile.TemporaryDirectory(prefix='tar-sparse-source-', dir=replay.source_work) as where:
        root = Path(where)
        source = {}
        evidence = {}
        for name, (size, writes) in authored_sources().items():
            evidence[name], source[name] = source_file(root / name, size, writes)
        assert evidence['docs/islands.bin']['seek_extents'] == [[4096, 4096], [16384, 4096], [24576, 4096]]
        assert evidence['docs/full.bin']['seek_extents'] == [] and evidence['docs/full.bin']['disk_blocks'] == 0
        replay.observations['sources'] = evidence
        wrapped = None
        for version in VERSIONS:
            name = f'native-{version}-seek.tar'
            raw = replay.author_native(root, list(source), name, version, source)
            sparse = [entry for entry in replay.observations[name]['layout'] if entry.get('version')]
            assert [entry['version'] for entry in sparse] == [version] * 3
            if version == '1.0':
                wrapped = raw
        # GNU's raw hole scanner also elides the physically written zero extent. Real logical bytes remain unchanged.
        replay.author_native(root, list(source), 'native-1.0-raw-hole-detection.tar', '1.0', source, hole_detection='raw')
        many = 'docs/many.bin'
        size = 8192 * 111 + 17
        writes = [(8192 * i + 4096, bytes([i % 251 + 1]) * 4096) for i in range(110)]
        info, contents = source_file(root / many, size, writes)
        replay.observations['sources'][many] = info
        replay.author_native(root, [many, 'tail.txt'], 'native-1.0-multiblock-map.tar', '1.0', {many: contents, 'tail.txt': TAIL})
        record_many = replay.observations['native-1.0-multiblock-map.tar']['layout'][0]
        assert record_many['map_padded'] > 512
        assert wrapped is not None
        gz = subprocess.run(['/usr/bin/gzip', '-n', '-9'], input=wrapped, env=oracle_environment(),
                            capture_output=True, timeout=30, check=True).stdout
        (replay.fixtures / 'native-1.0-seek.tar.gz').write_bytes(gz)
        replay.observations['native-1.0-seek.tar.gz'] = dict(sha256=sha(gz), bytes=len(gz), expanded_bytes=len(wrapped), expanded_sha256=sha(wrapped))
        replay.native_results('native-1.0-seek.tar.gz', source, extract=True)


def basic_controls(replay):
    logical, regions, raw = SAMPLE_SIZE, SAMPLE_RANGES, SAMPLE_STORED
    for version in VERSIONS:
        stem = f'hand-{version}'
        good = lambda label, size, ranges, data, **kw: replay.hand(f'{stem}-{label}.tar', version, size, ranges, data, **kw)
        good('baseline-unaligned-offset', logical, regions, raw, disk=True)
        short = [(3, 5), (1025, 3), (logical, 0)]
        good('short-interior-contiguous', logical, short, b'helloXYZ', disk=True)
        good('short-interior-with-record-padding', logical, short, b'hello' + bytes(507) + b'XYZ',
             logical_payload=b'helloXYZ', disk=True)
        good('adjacent-regions', logical, [(3, 512), (515, 3), (logical, 0)], raw)
        good('empty-eof-sentinel', 0, [(0, 0)], b'')
        good('fully-sparse-eof-sentinel', logical, [(logical, 0)], b'')
        good('trailing-hole-no-eof-sentinel', logical, regions[:2], raw, disk=True)
        good('eof-sentinel-middle', logical, [regions[0], regions[2], regions[1]], raw)
        good('repeat-eof-sentinel', logical, regions + [(logical, 0)], raw)
        good('zero-length-inside-hole', logical, [regions[0], (999, 0), *regions[1:]], raw)
        good('out-of-order', logical, [regions[1], regions[0], regions[2]], raw)
        good('overlap', logical, [(2, 512), (100, 3), regions[2]], raw)
        good('region-past-logical', logical, [regions[0], (8192, 3)], raw)
        good('sum-undershoots-stored-body', logical, regions, raw + b'X')
        good('sum-overshoots-stored-body', logical, regions, raw[:-1])
        good('pax-size-physical-override', logical, regions, raw, extra_pax=[('size', len(raw) + (512 if version == '1.0' else 0))],
             header_size=1640, disk=True)
        good('nonregular-type', logical, regions, raw, typeflag=b'5')
        good('logical-size-limit', 2_147_483_649, [(7, 5), (2_147_483_649, 0)], b'hello', oracle=False)
    for version in ('0.1', '1.0'):
        replay.hand(f'hand-{version}-path-conflict.tar', version, logical, regions, raw,
                    extra_pax=[('path', 'docs/posix.bin')], expected_names=('docs/probe.bin', 'docs/posix.bin', 'tail.txt'))
        longpath = 'docs/' + 'sparse-' * 16 + 'unicode.bin'
        replay.hand(f'hand-{version}-long-sparse-name.tar', version, logical, regions, raw, real_name=longpath,
                    expected_names=(longpath, 'tail.txt'), disk=True)
    replay.hand('hand-0.0-long-pax-path.tar', '0.0', logical, regions, raw,
                stored_name='docs/short.bin', extra_pax=[('path', longpath)], expected_names=(longpath, 'tail.txt'), disk=True)
    utf8path = 'docs/żółć.bin'
    replay.hand('hand-1.0-utf8-sparse-name.tar', '1.0', logical, regions, raw, real_name=utf8path,
                expected_names=(utf8path, 'tail.txt'), disk=True)


def map_controls(replay):
    logical, regions, raw = SAMPLE_SIZE, SAMPLE_RANGES, SAMPLE_STORED
    v0_properties = [('GNU.sparse.size', logical), ('GNU.sparse.numblocks', 3),
                     ('GNU.sparse.offset', 3), ('GNU.sparse.numbytes', 512),
                     ('GNU.sparse.offset', 1025), ('GNU.sparse.numbytes', 3),
                     ('GNU.sparse.offset', 8193), ('GNU.sparse.numbytes', 0)]
    v01_properties = [('GNU.sparse.size', logical), ('GNU.sparse.numblocks', 3),
                      ('GNU.sparse.name', 'docs/probe.bin'), ('GNU.sparse.map', '3,512,1025,3,8193,0')]
    variants = [
        ('0.0', 'count-mismatch', dict(properties=v0_properties[:1] + [('GNU.sparse.numblocks', 4)] + v0_properties[2:])),
        ('0.0', 'unpaired-offset', dict(properties=v0_properties[:-1])),
        ('0.0', 'reversed-key-order', dict(properties=v0_properties[:2] + [v0_properties[3], v0_properties[2]] + v0_properties[4:])),
        ('0.0', 'invalid-negative-offset', dict(properties=v0_properties[:2] + [('GNU.sparse.offset', '-1')] + v0_properties[3:])),
        ('0.0', 'interleaved-ordinary-pax', dict(properties=v0_properties[:3] + [('comment', 'independent attribute')] + v0_properties[3:])),
        ('0.1', 'count-mismatch', dict(properties=v01_properties[:1] + [('GNU.sparse.numblocks', 4)] + v01_properties[2:])),
        ('0.1', 'odd-map-fields', dict(properties=v01_properties[:-1] + [('GNU.sparse.map', '3,512,1025,3,8193')])),
        ('0.1', 'trailing-comma', dict(properties=v01_properties[:-1] + [('GNU.sparse.map', '3,512,1025,3,8193,0,')])),
        ('0.1', 'empty-map-token', dict(properties=v01_properties[:-1] + [('GNU.sparse.map', '3,512,,1025,3,8193,0')])),
        ('0.1', 'spaces-in-map', dict(properties=v01_properties[:-1] + [('GNU.sparse.map', '3,512, 1025,3,8193,0')])),
        ('0.1', 'repeated-inconsistent-map', dict(properties=v01_properties + [('GNU.sparse.map', '3,512,1026,3,8193,0')])),
        ('1.0', 'count-mismatch', dict(map_bytes=body_map(regions).replace(b'3\n', b'4\n', 1))),
        ('1.0', 'missing-map-line', dict(map_bytes=body_map(regions)[:-2])),
        ('1.0', 'nonzero-map-padding', dict(map_pad_byte=0x58)),
        ('1.0', 'invalid-negative-offset', dict(map_bytes=body_map(regions).replace(b'\n3\n', b'\n-1\n', 1))),
        ('1.0', 'nondigit-map-character', dict(map_bytes=body_map(regions).replace(b'1025\n', b'102x\n', 1))),
        ('1.0', 'leading-zero-number', dict(map_bytes=body_map(regions).replace(b'1025\n', b'01025\n', 1))),
        ('1.0', 'carriage-return', dict(map_bytes=body_map(regions).replace(b'1025\n', b'1025\r\n', 1))),
    ]
    for version, label, options in variants:
        replay.hand(f'hand-{version}-{label}.tar', version, logical, regions, raw, **options)
    for label, major, minor in (('major', 2, 0), ('minor', 1, 1)):
        properties = [('GNU.sparse.major', major), ('GNU.sparse.minor', minor),
                      ('GNU.sparse.name', 'docs/probe.bin'), ('GNU.sparse.realsize', logical)]
        replay.hand(f'hand-1.0-unknown-{label}-version.tar', '1.0', logical, regions, raw, properties=properties)
    replay.hand('hand-1.0-empty-map.tar', '1.0', 0, [], b'')
    replay.hand('hand-1.0-fully-sparse-empty-map.tar', '1.0', logical, [], b'')
    replay.hand('hand-0.0-fully-sparse-empty-map.tar', '0.0', logical, [], b'')
    replay.hand('hand-0.1-fully-sparse-empty-map.tar', '0.1', logical, [], b'')
    # Keep the valid extents and packed body. This decimal is exactly 3 + 2**64.
    overflow_map = body_map(regions).replace(b'\n3\n', b'\n18446744073709551619\n', 1)
    for label, map_data in [('overflow-64-bit-value', overflow_map),
                            ('huge-count', b'9223372036854775807\n'), ('unterminated-unbounded-decimal', b'9' * 511)]:
        replay.hand(f'hand-1.0-{label}.tar', '1.0', logical, regions, raw, map_bytes=map_data, oracle=False)


def main():
    if not __debug__:
        raise SystemExit('The fixture replay requires validation assertions to be enabled.')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--gnu-tar', required=True, type=Path)
    parser.add_argument('--bsdtar', required=True, type=Path)
    parser.add_argument('--source-work', type=Path, default=Path('/tmp'))
    parser.add_argument('--output', type=Path, required=True)
    args = parser.parse_args()
    replay = Replay(args.gnu_tar, args.bsdtar, args.output, args.source_work)
    native_matrix(replay)
    basic_controls(replay)
    map_controls(replay)
    replay.save()


if __name__ == '__main__':
    main()
