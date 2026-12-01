#!/usr/bin/env python3
"""Native ZIP producers and original synthetic payloads. Executable prefixes are only copied."""
from pathlib import Path
import hashlib
import os
import shutil
import subprocess

HERE = Path(__file__).resolve().parent
SEVEN = (os.environ.get("OFFICEIMO_TEST_7ZZ") or shutil.which("7zz") or shutil.which("7z")
         or "/mnt/d/Dev/Scratch/officeimo-archives-4-readiness/rar-tools/7zz")
ZIP = os.environ.get("OFFICEIMO_TEST_ZIP", "zip")
SFX = Path(os.environ.get("OFFICEIMO_TEST_UNZIPSFX", "/usr/bin/unzipsfx"))
ENV = {key: value for key, value in os.environ.items() if key not in {"ZIPOPT", "UNZIPOPT"}}
ENV.update(TZ="UTC", LC_ALL="C.UTF-8")
LARGE = b"".join(hashlib.sha256(i.to_bytes(4, "little")).digest() + b"Zip!" * 2 for i in range(8192))
LATE = b"independent short ZIP record in a later physical disk\n" * 123
FIXED_TIME = 1577836800


PINS = {
    "zip": "7e79c60c3d1e182664a1bce9a70a13462e5da4a087ae5aa75950695ce7431b0a",
    "7zz": "f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5",
    "unzip": "b582f2d782989a4d0105284b8032b076222eb29a6c141b5c53b792c864199396",
    "tar.exe": "a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e",
    "unzipsfx": "3cb8ed0102ae69e66f913ebcd73f264f3473dc4f72634fd447a792c74c3c9fca",
}


def pinned_bytes(tool, expected):
    path = Path(shutil.which(str(tool)) or tool)
    data = path.read_bytes()
    if hashlib.sha256(data).hexdigest() != PINS[expected]:
        raise ValueError(f"{expected}: oracle does not match the pinned SHA-256")
    return data


def require_checks():
    if not __debug__:
        raise RuntimeError("Run native ZIP evidence without Python optimization")


def run(*argv, data=None, cwd=HERE):
    kwargs = {"stdin": subprocess.DEVNULL} if data is None else {"input": data}
    return subprocess.run(argv, capture_output=True, cwd=cwd, env=ENV, check=False, timeout=30, **kwargs)


def checked(*argv, **kwargs):
    result = run(*argv, **kwargs)
    assert result.returncode == 0, (argv, result.stdout[:100], result.stderr)
    return result.stdout


def seed(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    path.chmod(0o644)
    os.utime(path, (FIXED_TIME, FIXED_TIME))


def main():
    require_checks()
    pinned_bytes(ZIP, "zip")
    pinned_bytes(SEVEN, "7zz")
    stub = pinned_bytes(SFX, "unzipsfx")
    for name in ("native-classic", "native-stream", "native-paused", "native-central", "native-byte", "prefix"):
        (HERE / name).mkdir()
    seed(HERE / "native-classic" / "large.bin", LARGE)
    seed(HERE / "native-classic" / "late.bin", LATE)
    checked(ZIP, "-q", "-X", "-6", "-s", "64k", "classic.zip", "large.bin", "late.bin",
            cwd=HERE / "native-classic")
    checked(ZIP, "-q", "-X", "-6", "-s", "64k", "stream.zip", "-", data=LARGE, cwd=HERE / "native-stream")
    seed(HERE / "native-paused" / "large.bin", LARGE)
    checked(ZIP, "-q", "-X", "-6", "-s", "64k", "-sp", "paused.zip", "large.bin",
            data=b"\n" * 16, cwd=HERE / "native-paused")
    checked(ZIP, "-q", "-X", "-s", "64k", "small.zip", "late.bin", cwd=HERE / "native-classic")
    many = [f"entry-{index:04}-" + "L" * 165 for index in range(400)]
    for name in many:
        seed(HERE / "native-central" / name, b"")
    checked(ZIP, "-q", "-X", "-0", "-s", "64k", "central.zip", "-@",
            data=("\n".join(many) + "\n").encode(), cwd=HERE / "native-central")
    seed(HERE / "native-byte" / "large.bin", LARGE)
    seed(HERE / "native-byte" / "late.bin", LATE)
    checked(SEVEN, "a", "-tzip", "-mm=Deflate", "-mx=5", "-v64k", "bytes.zip", "large.bin", "late.bin",
            cwd=HERE / "native-byte")
    seed(HERE / "prefix" / "late.bin", LATE)
    checked(ZIP, "-q", "-X", "-6", "plain.zip", "late.bin", cwd=HERE / "prefix")
    original_zip = (HERE / "prefix" / "plain.zip").read_bytes()
    seed(HERE / "prefix" / "reference-stub.bin", stub)
    seed(HERE / "prefix" / "unaltered-offsets.zip", stub + original_zip)
    seed(HERE / "prefix" / "adjusted-offsets.zip", stub + original_zip)
    checked(ZIP, "-A", "adjusted-offsets.zip", cwd=HERE / "prefix")


if __name__ == "__main__":
    main()
