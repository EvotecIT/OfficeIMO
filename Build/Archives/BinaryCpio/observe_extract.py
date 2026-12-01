"""Observe GNU and Libarchive extraction into a temporary directory on the scratch drive."""

import hashlib
import json
import os
import pathlib
import stat
import subprocess
import tempfile

ROOT = pathlib.Path(__file__).resolve().parent
SCREENED_INPUTS = [
    'fixtures/gnu-bin-le.cpio', 'fixtures/gnu-bin-be.cpio',
    'fixtures/gnu-bin-le-wide.cpio', 'fixtures/gnu-bin-be-wide.cpio',
    'controls/mtime-upper-bit-le.cpio', 'controls/mtime-upper-bit-be.cpio',
    'controls/hardlink-zero-body-first.cpio', 'controls/hardlink-zero-body-last.cpio',
    'controls/hardlink-conflicting-payloads.cpio',
    'controls/hardlink-same-inode-other-device.cpio',
    'controls/hardlink-same-inode-single-link.cpio',
    'controls/symlink-embedded-nul.cpio',
]


def describe(root):
    entries = {}
    regular_inodes = {}
    for path in sorted(pathlib.Path(root).rglob('*')):
        name = path.relative_to(root).as_posix()
        st = path.lstat()
        if stat.S_ISLNK(st.st_mode):
            entries[name] = {'type': 'symbolic link', 'target': os.readlink(path)}
        elif stat.S_ISDIR(st.st_mode):
            entries[name] = {'type': 'directory'}
        elif stat.S_ISREG(st.st_mode):
            data = path.read_bytes()
            file_info = {'type': 'regular file', 'length': len(data), 'mtime': int(st.st_mtime)}
            if len(data) <= 16:
                file_info['hex'] = data.hex()
            else:
                file_info['sha256'] = hashlib.sha256(data).hexdigest()
            entries[name] = file_info
            regular_inodes.setdefault((st.st_dev, st.st_ino), []).append(name)
    groups = sorted(names for names in regular_inodes.values() if len(names) > 1)
    return entries, groups


readers = {
    'gnu_cpio': [ROOT / 'oracles/gnu/usr/bin/cpio', '-idmu', '--quiet', '--no-preserve-owner', '-F'],
    'linux_bsdtar': [ROOT / 'oracles/bsd/usr/bin/bsdtar', '--no-same-owner', '-xf'],
}
report = {}
for reader, command in readers.items():
    report[reader] = {}
    for rel in SCREENED_INPUTS:
        with tempfile.TemporaryDirectory(prefix='oracle-extract-', dir=ROOT) as output:
            extract = subprocess.run(
                [*command, ROOT / rel], cwd=output, env=os.environ | {'LC_ALL': 'C', 'TZ': 'UTC'},
                capture_output=True, timeout=10, check=False,
            )
            entries, hardlink_groups = describe(output)
            report[reader][rel] = {
                'exit': extract.returncode, 'stderr': extract.stderr.decode('utf-8', 'backslashreplace'),
                'entries': entries, 'hardlink_groups': hardlink_groups,
            }
print(json.dumps(report, indent=2, sort_keys=True))
