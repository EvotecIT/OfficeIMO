#!/usr/bin/env python3
"""Write TAR fixtures whose member size needs a GNU base-256 number field.

A size field holds at most 11 octal digits, 8 GiB - 1. Each producer archives one 8 GiB + 12,345-byte file, zero apart
from a 24-byte marker at its end, which is created sparse so it takes no disk space. The archives are about 8 GiB, so
only the bytes around the zeros are kept: everything before the member data, and the last 4 KiB of the data with
everything after it. The script checks that the bytes it drops are all zeros, and records the full archive's length and
SHA-256, which a reader can rebuild from the two parts.

Producers: GNU tar (`gtar`, or `tar` when it is GNU tar), bsdtar and CPython's tarfile. Each runs when available.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shlex
import shutil
import subprocess
import sys
import tarfile
import tempfile

SIZE = 8 * 1024 ** 3 + 12345
MARKER = b"end of the large member\n"
MTIME = 1704164645
KEPT_DATA = 4096
CHUNK = 1 << 20


def gnu_tar():
    for name in ("gtar", "tar"):
        path = shutil.which(name)
        if path and "GNU tar" in subprocess.run([path, "--version"], capture_output=True, text=True).stdout:
            return path
    return None


def capture(stream, prefix_length, suffix_start):
    """Hashes the whole archive, keeps its prefix and suffix and checks that everything between them is zero."""
    digest = hashlib.sha256()
    prefix = bytearray()
    suffix = bytearray()
    position = 0
    while True:
        chunk = stream.read(CHUNK)
        if not chunk:
            break
        digest.update(chunk)
        end = position + len(chunk)
        if position < prefix_length:
            prefix += chunk[: prefix_length - position]
        if end > suffix_start:
            suffix += chunk[max(0, suffix_start - position):]
        low, high = max(position, prefix_length), min(end, suffix_start)
        if low < high and chunk[low - position: high - position].count(0) != high - low:
            sys.exit(f"Unexpected nonzero bytes between {low} and {high}.")
        position = end
    return bytes(prefix), bytes(suffix), position, digest.hexdigest()


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as work:
        root = Path(work)
        large = root / "large.bin"
        with large.open("wb") as file:
            file.truncate(SIZE - len(MARKER))
            file.seek(SIZE - len(MARKER))
            file.write(MARKER)
        large.chmod(0o644)
        os.utime(large, (MTIME, MTIME))

        producers = []
        gnu = gnu_tar()
        if gnu:
            version = subprocess.run([gnu, "--version"], capture_output=True, text=True).stdout.splitlines()[0]
            producers.append(("gnu-tar", version, [gnu, "--format=gnu", "--owner=0", "--group=0", "--numeric-owner",
                                                   f"--mtime=@{MTIME}", "--mode=644", "-cf", "-", "-C", str(root), "large.bin"]))
        bsdtar = shutil.which("bsdtar")
        if bsdtar:
            version = subprocess.run([bsdtar, "--version"], capture_output=True, text=True).stdout.strip()
            producers.append(("bsdtar-gnutar", version, [bsdtar, "--format", "gnutar", "--no-xattrs", "--no-mac-metadata",
                                                         "--uid", "0", "--gid", "0", "--uname", "", "--gname", "", "-cf", "-",
                                                         "-C", str(root), "large.bin"]))
        producers.append(("python-gnu", f"CPython {sys.version.split()[0]} tarfile, GNU_FORMAT", None))

        records = []
        for name, version, command in producers:
            # One 512-byte header, the data, then padding to a block and the end-of-archive record.
            prefix_length, suffix_start = 512, 512 + SIZE - KEPT_DATA
            if command:
                environment = dict(os.environ, COPYFILE_DISABLE="1")
                process = subprocess.Popen(command, stdout=subprocess.PIPE, env=environment)
                prefix, suffix, length, digest = capture(process.stdout, prefix_length, suffix_start)
                if process.wait() != 0:
                    sys.exit(f"{name} failed.")
            else:
                read, write = os.pipe()
                pid = os.fork()
                if pid == 0:
                    os.close(read)
                    with os.fdopen(write, "wb") as pipe, tarfile.open(fileobj=pipe, mode="w|", format=tarfile.GNU_FORMAT) as tar:
                        info = tar.gettarinfo(str(large), "large.bin")
                        info.uid = info.gid = 0
                        info.uname = info.gname = ""
                        info.mtime = MTIME
                        with large.open("rb") as source:
                            tar.addfile(info, source)
                    os._exit(0)
                os.close(write)
                with os.fdopen(read, "rb") as pipe:
                    prefix, suffix, length, digest = capture(pipe, prefix_length, suffix_start)
                if os.waitpid(pid, 0)[1] != 0:
                    sys.exit(f"{name} failed.")
            if prefix[124] & 0x80 == 0:
                sys.exit(f"{name} did not write a base-256 size.")
            # Producers that wrote the same archive share one pair of parts.
            parts = next((record["parts"] for record in records if record["sha256"] == digest), name)
            if parts == name:
                (output / f"{name}.prefix").write_bytes(prefix)
                (output / f"{name}.suffix").write_bytes(suffix)
            records.append({
                "name": name,
                "parts": parts,
                "producer": version,
                "command": shlex.join([Path(command[0]).name, *command[1:-3], "-C", "<work>", "large.bin"]) if command else
                "tarfile.open(mode='w|', format=tarfile.GNU_FORMAT).addfile(large.bin with uid, gid 0 and empty names)",
                "length": length,
                "zeroBytes": suffix_start - prefix_length,
                "sha256": digest,
            })
            print(json.dumps(records[-1]))

    manifest = {
        "license": "CC0-1.0; generated fixture archives dedicated to the public domain. No producer binaries are included.",
        "source": f"large.bin: {SIZE} bytes, zeros apart from the final {len(MARKER)}-byte line {MARKER.decode().strip()!r}, "
                  "mode 0644, modified 2024-01-02T03:04:05Z.",
        "layout": "Each archive is <parts>.prefix, then zeroBytes zero bytes, then <parts>.suffix; length and sha256 "
                  "describe the whole archive.",
        "script": "Build/Archives/new_tar_base256_fixtures.py",
        "fixtures": records,
    }
    (output / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
