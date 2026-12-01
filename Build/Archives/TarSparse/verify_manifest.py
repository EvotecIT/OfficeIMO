#!/usr/bin/env python3
"""Verify the frozen sparse TAR fixtures and unmodified native captures."""

import argparse
import hashlib
import json
from pathlib import Path
import re


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def verify(folder, entries):
    if {path.name for path in folder.iterdir()} != set(entries):
        raise SystemExit(f'File inventory differs: {folder}')
    for name, digest in entries.items():
        if not re.fullmatch(r'[0-9A-Za-z._-]+', name) or name in ('.', '..') or sha(folder / name) != digest:
            raise SystemExit(f'Digest or path differs: {name}')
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


def main():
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
    print(f'{verify(root / "fixtures", fixtures)} portable fixture hashes and {verify(root / "native-raw", native)} native capture hashes verified')
    print(f'Manifest SHA-256 {sha(manifest)}')


if __name__ == '__main__':
    main()
