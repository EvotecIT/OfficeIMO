"""Generate small 7z and ZIP archives whose members use PPMd, with generated member data."""

import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import tempfile
import zlib


def letters(count):
    """Five letters with fixed odds from a 32-bit linear congruential generator."""
    state, data = 1, bytearray()
    for _ in range(count):
        state = (state * 1103515245 + 12345) & 0xFFFFFFFF
        value = state >> 16 & 255
        data.append(97 if value < 160 else 98 if value < 220 else 99 if value < 245 else 100 if value < 253 else 101)
    return bytes(data)


def inputs():
    lines = "".join(f"Line {line}: Harbour lights, chapter {line * 7 % 13}.\r\n" for line in range(300))
    return {
        "letters.txt": letters(60000),
        "letters-short.txt": letters(30000),
        "lines.txt": lines.encode("ascii"),
        "ramp.bin": bytes(index // 2 * (3 + index % 2 * 4) & 255 for index in range(8192)),
    }


SEVENZIP = ["-t7z", "-mhc=off", "-mmt=off", "-mtm=off"]
ZIP = ["-tzip", "-mm=PPMd", "-mmt=off", "-mtc=off"]
PROFILES = {
    "variant-h-solid.7z": (SEVENZIP + ["-m0=PPMd:o=16:mem=64k", "-ms=on"], ["letters-short.txt", "lines.txt", "ramp.bin"]),
    "variant-h-delta.7z": (SEVENZIP + ["-m0=Delta:2", "-m1=PPMd:o=2:mem=1m"], ["ramp.bin"]),
    "variant-h-aes.7z": (SEVENZIP + ["-m0=PPMd:o=8:mem=1m", "-mhe=on", "-pfixture"], ["lines.txt"]),
    "variant-i-restart.zip": (ZIP + ["-mo=16", "-mmem=1m", "-mx=5"], ["letters.txt", "lines.txt"]),
    "variant-i-trim.zip": (ZIP + ["-mo=16", "-mmem=1m", "-mx=9"], ["letters.txt"]),
    "variant-i-zipcrypto.zip": (ZIP + ["-mo=6", "-mmem=1m", "-mem=ZipCrypto", "-pfixture"], ["lines.txt"]),
    "variant-i-aes.zip": (ZIP + ["-mo=6", "-mmem=1m", "-mem=AES256", "-pfixture"], ["lines.txt"]),
}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sevenzip", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    producer = args.sevenzip.resolve(strict=True)
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    members = inputs()
    banner = subprocess.run([producer], capture_output=True, text=True, check=True).stdout.strip().splitlines()[0]
    manifest = {
        "producer": banner.split(" : ")[0],
        "source": "https://www.7-zip.org/download.html",
        "generator": "../../../../Build/Archives/New-PpmdFixtures.py",
        "verification": "7zz t applied to each untouched archive.",
        "note": "Encrypted archives use a random salt, so their bytes change with every run.",
        "inputs": {name: {"length": len(data), "crc32": f"{zlib.crc32(data):08x}", "sha256": hashlib.sha256(data).hexdigest()}
                   for name, data in members.items()},
        "fixtures": [],
    }
    with tempfile.TemporaryDirectory() as staging:
        folder = Path(staging)
        for name, data in members.items():
            (folder / name).write_bytes(data)
        for name, (switches, names) in PROFILES.items():
            subprocess.run([producer, "a", *switches, name, *names], cwd=folder, check=True, stdout=subprocess.DEVNULL)
            subprocess.run([producer, "t", "-pfixture", name], cwd=folder, check=True, stdout=subprocess.DEVNULL)
            data = (folder / name).read_bytes()
            (output / name).write_bytes(data)
            manifest["fixtures"].append({
                "file": name,
                "command": " ".join(["7zz a", *switches, name, *names]),
                "sha256": hashlib.sha256(data).hexdigest(),
            })
    (output / "manifest.json").write_bytes((json.dumps(manifest, indent=2) + "\n").encode("utf-8"))


if __name__ == "__main__":
    main()
