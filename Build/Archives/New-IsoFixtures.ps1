# Regenerates the ISO fixtures with the pinned macOS DiskImages and bsdtar producers.
[CmdletBinding()]
param(
    [string] $Destination = (Join-Path $PSScriptRoot '../../Sources/OfficeIMO.Archives.Tests/Fixtures/Iso9660')
)

$ErrorActionPreference = 'Stop'
if (-not $IsMacOS) { throw 'These fixtures require the pinned macOS producers.' }
$macOS = ((& sw_vers -productVersion).Trim() + ' (' + (& sw_vers -buildVersion).Trim() + ')')
$bsdtar = (& /usr/bin/bsdtar --version).Trim()
if ($macOS -ne '27.2.1 (26B131)' -or $bsdtar -notlike 'bsdtar 3.5.3 - libarchive 3.7.4 *') {
    throw "Producer pins differ. Found macOS $macOS and $bsdtar."
}

$Destination = [System.IO.Path]::GetFullPath($Destination)
$scratch = Join-Path ([System.IO.Path]::GetTempPath()) "officeimo-iso-$([Guid]::NewGuid().ToString('N'))"
$null = New-Item -ItemType Directory -Path $scratch
try {
    # Give the producers fixed filesystem mtimes and a deterministic TAR device record.
    # Canonicalize clock- and host-dependent descriptor dates, recording dates and PX owner fields.
    # Names, allocation, directory structure, RRIP flags, device numbers and payload bytes are producer output.
    $script = @'
import hashlib
import json
import os
from pathlib import Path
import struct
import subprocess
import sys
import tarfile

scratch, output = map(Path, sys.argv[1:3])
epoch = 946684800
environ = dict(os.environ, TZ="UTC", LC_ALL="en_US.UTF-8", SOURCE_DATE_EPOCH=str(epoch))
deep = "/".join("abcdefghi")
long_name = "n" * 239 + "-café.txt"
rock = {
    "runner.sh": b"#!/bin/sh\nexit 0\n",
    "café.txt": b"Rock Ridge and Joliet\n",
    "docs/" + long_name: b"Continuation area\n",
    deep + "/leaf.txt": b"Relocated directory\n",
}
rock_dirs = ["docs", "empty"] + ["/".join("abcdefghi"[:n]) for n in range(1, 10)]
apple = {"Notes Archive/Résumé.txt": b"Apple Joliet\n", "READ.ME": b"Primary filename\n"}

def tar_entry(name, kind, mode, size=0):
    entry = tarfile.TarInfo(name)
    entry.type, entry.mode, entry.size = kind, mode, size
    entry.uid = entry.gid = 0
    entry.mtime = epoch
    entry.pax_headers = {"atime": str(epoch), "ctime": str(epoch)}
    return entry

def run(*arguments):
    subprocess.run(arguments, check=True, env=environ)

def materialize(root, payloads, directories):
    root.mkdir()
    for name in directories:
        (root / name).mkdir(parents=True, exist_ok=True)
    for name, payload in payloads.items():
        path = root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(payload)
        path.chmod(0o755 if name == "runner.sh" else 0o644)

def fix_times(root):
    for path in sorted(root.rglob("*"), reverse=True):
        if path.is_dir():
            path.chmod(0o755)
        os.utime(path, (epoch, epoch), follow_symlinks=False)
    root.chmod(0o755)
    os.utime(root, (epoch, epoch))

with tarfile.open(scratch / "device.tar", "w", format=tarfile.PAX_FORMAT) as source:
    device = tar_entry("fixture-device", tarfile.CHRTYPE, 0o600)
    device.devmajor, device.devminor = 1, 3
    source.addfile(device)

rock_dir = scratch / "rock-ridge"
materialize(rock_dir, rock, rock_dirs)
os.link(rock_dir / "runner.sh", rock_dir / "copy-of-runner.sh")
os.symlink("/./docs/../café.txt", rock_dir / "symlink")
fix_times(rock_dir)
bsdtar_path = scratch / "bsdtar.iso"
run("/usr/bin/bsdtar", "-cf", str(bsdtar_path), "--format", "iso9660", "--options", "iso9660:!pad",
    "--no-recursion", "--uid", "0", "--gid", "0", "-C", str(rock_dir),
    ".", *rock_dirs, *rock, "copy-of-runner.sh", "symlink", "@" + str(scratch / "device.tar"))

apple_dir = scratch / "apple"
materialize(apple_dir, apple, [])
fix_times(apple_dir)
apple_path = scratch / "hdiutil.iso"
run("/usr/bin/hdiutil", "makehybrid", "-quiet", "-iso", "-joliet", "-default-volume-name", "OFFICEIMO", "-o",
    str(apple_path), str(apple_dir))

SHORT = bytes([100, 1, 1, 0, 0, 0, 0])
LONG = b"2000010100000000\0"
SECTOR = 2048

def normalize(path):
    image = bytearray(path.read_bytes())
    def le(position):
        return struct.unpack_from("<I", image, position)[0]
    def fields(start, end):
        while start + 4 <= end and image[start + 2] >= 4:
            tag, length, version = struct.unpack_from("2sBB", image, start)
            if tag == b"ST":
                break
            if tag == b"CE":
                target = le(start + 4) * SECTOR + le(start + 12)
                fields(target, target + le(start + 20))
            if tag == b"PX" and version == 1:
                image[start + 20:start + 36] = bytes(16)
            if tag == b"TF":
                flags = image[start + 4]
                stamp = LONG if flags & 128 else SHORT
                stamp_bytes = stamp * bin(flags & 127).count("1")
                assert len(stamp_bytes) == length - 5
                image[start + 5:start + length] = stamp_bytes
            start += length

    for offset in range(16 * SECTOR, len(image), SECTOR):
        kind = image[offset]
        assert image[offset + 1:offset + 6] == b"CD001"
        if kind == 255:
            break
        if kind not in (1, 2):
            continue
        image[offset + 813:offset + 847] = LONG * 2
        image[offset + 864:offset + 881] = LONG
        image[offset + 174:offset + 181] = SHORT
        table = le(offset + 140) * SECTOR
        end = table + le(offset + 132)
        while table < end:
            directory = le(table + 2) * SECTOR
            table += 8 + (image[table] + 1) // 2 * 2
            size = le(directory + 10)
            for block in range(directory, directory + size, SECTOR):
                position = block
                while position < block + SECTOR and image[position]:
                    length = image[position]
                    name_length = image[position + 32]
                    image[position + 18:position + 25] = SHORT
                    fields(position + 33 + name_length + (1 - name_length % 2), position + length)
                    position += length
    # bsdtar places an unreferenced producer record after the descriptor terminator.
    info = 19 * SECTOR
    if image[info:info + 5] == b"INFO ":
        image[info + 5:info + 29] = b"Sat Jan  1 00:00:00 2000"
    return image

def sha(data):
    return hashlib.sha256(data).hexdigest()

def members(payloads, directories, **other):
    return dict(sorted({
        **{name: {"kind": "File", "sha256": sha(data)} for name, data in payloads.items()},
        **{name + "/": {"kind": "Directory"} for name in directories},
        **other,
    }.items()))

output.mkdir(parents=True, exist_ok=True)
manifest = {}
for path, producer, expected in [
    (bsdtar_path, "bsdtar 3.5.3 / libarchive 3.7.4", members(
        {**{name: data for name, data in rock.items() if name != "runner.sh"}, "copy-of-runner.sh": rock["runner.sh"]}, rock_dirs,
        **{"runner.sh": {"kind": "HardLink", "target": "copy-of-runner.sh"},
           "symlink": {"kind": "SymbolicLink", "target": "/./docs/../café.txt"},
           "fixture-device": {"kind": "Special"}})),
    (apple_path, "hdiutil / macOS 27.2.1 (26B131)", members(apple, ["Notes Archive"])),
]:
    data = normalize(path)
    (output / path.name).write_bytes(data)
    manifest[path.name] = {"producer": producer, "sha256": sha(data), "members": expected}
(output / "manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
'@
    $generator = Join-Path $scratch 'generate.py'
    [System.IO.File]::WriteAllText($generator, $script)
    & python3 $generator $scratch $Destination
    if ($LASTEXITCODE -ne 0) { throw "ISO fixture generation failed (exit code $LASTEXITCODE)." }
} finally {
    Remove-Item -LiteralPath $scratch -Recurse -Force
}
