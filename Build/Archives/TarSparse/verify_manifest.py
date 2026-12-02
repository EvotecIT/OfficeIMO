#!/usr/bin/env python3
"""Verify the frozen sparse TAR fixtures and unmodified native captures."""

import argparse
import hashlib
import json
from pathlib import Path
import re

from sparse_wire import normalize_producer


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def verify_inventory(folder, entries):
    if {path.name for path in folder.iterdir()} != set(entries):
        raise SystemExit(f'File inventory differs: {folder}')
    for name in entries:
        if not re.fullmatch(r'[0-9A-Za-z._-]+', name) or name in ('.', '..'):
            raise SystemExit(f'Invalid fixture path: {name}')


def verify(folder, entries):
    verify_inventory(folder, entries)
    for name, digest in entries.items():
        if sha(folder / name) != digest:
            raise SystemExit(f'Digest differs: {name}')
    return len(entries)


def unique_names(pairs):
    entries = {}
    for name, digest in pairs:
        if name in entries:
            raise SystemExit(f'Duplicate native capture name: {name}')
        entries[name] = digest
    return entries


def read_native_manifest(path):
    return json.loads(path.read_text(encoding='ascii'), object_pairs_hook=unique_names)


def verify_native_inventory(recorded, current):
    if current.keys() != recorded.keys():
        raise SystemExit('Native capture inventory differs from the recorded fixture set')
    if len(set(current.values())) != len(current):
        raise SystemExit('Native captures for distinct cases have identical digests')


def verify_native_mapping(folder, native, fixtures):
    verify_inventory(folder, native)
    for name, digest in native.items():
        raw = (folder / name).read_bytes()
        if hashlib.sha256(raw).hexdigest() != digest:
            raise SystemExit(f'Native capture digest differs: {name}')
        try:
            normalized = normalize_producer(raw)
        except ValueError as error:
            raise SystemExit(f'Invalid native capture {name}: {error}') from error
        if hashlib.sha256(normalized).hexdigest() != fixtures.get(name):
            raise SystemExit(f'Native capture does not match the portable case: {name}')
    return len(native)


def main():
    if not __debug__:
        raise SystemExit('The fixture verifier requires validation assertions to be enabled.')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('evidence', type=Path)
    root = parser.parse_args().evidence.resolve(strict=True)
    manifest = root / 'SHA256SUMS'
    fixtures = {}
    for line in manifest.read_text(encoding='ascii').splitlines():
        match = re.fullmatch(r'([0-9a-f]{64})  fixtures/([0-9A-Za-z._-]+)', line)
        if match is None or match[2] in fixtures:
            raise SystemExit(f'Bad manifest entry: {line!r}')
        fixtures[match[2]] = match[1]
    raw_manifest = 'native-raw-sha256.json'
    native = read_native_manifest(root / raw_manifest)
    recorded = read_native_manifest(Path(__file__).with_name('evidence') / raw_manifest)
    verify_native_inventory(recorded, native)
    portable_count = verify(root / "fixtures", fixtures)
    native_count = verify_native_mapping(root / "native-raw", native, fixtures)
    print(f'{portable_count} portable fixture hashes and {native_count} mapped native capture hashes verified')
    print(f'Manifest SHA-256 {sha(manifest)}')


if __name__ == '__main__':
    main()
