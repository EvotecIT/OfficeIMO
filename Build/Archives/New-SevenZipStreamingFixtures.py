"""Generate small 7-Zip archives with a large solid folder and pinned payloads."""

import argparse
import hashlib
from pathlib import Path
import subprocess
import tempfile
import zlib


PROFILES = {
    "streaming-solid.7z": ("-m0=LZMA2:d=64k",),
    "streaming-solid-lzma.7z": ("-m0=LZMA:d=64k",),
    "streaming-solid-delta.7z": ("-m0=Delta:2", "-m1=LZMA2:d=64k"),
}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sevenzip", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    producer = args.sevenzip.resolve(strict=True)
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    block = bytes((index * 63 + (index // 113) * 31) % 256 for index in range(65536))
    inputs = {"a-small.bin": block[:513], "z-large.bin": block * 80}
    for name, data in inputs.items():
        print(f"{name} {len(data)} bytes CRC-32 {zlib.crc32(data):08x} SHA-256 {hashlib.sha256(data).hexdigest()}")
    with tempfile.TemporaryDirectory() as staging:
        folder = Path(staging)
        for name, data in inputs.items():
            (folder / name).write_bytes(data)
        for name, methods in PROFILES.items():
            archive = folder / name
            subprocess.run(
                [producer, "a", "-t7z", *methods, "-ms=on", "-mhc=off", "-mmt=off", "-mtm=off", name, *inputs],
                cwd=folder,
                check=True,
            )
            subprocess.run([producer, "t", name], cwd=folder, check=True)
            data = archive.read_bytes()
            (output / name).write_bytes(data)
            print(f"{name} SHA-256 {hashlib.sha256(data).hexdigest()}")


if __name__ == "__main__":
    main()
