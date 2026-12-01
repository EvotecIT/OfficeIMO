#!/usr/bin/env python3
"""Reproduce the two unencrypted ZIP method 12 data descriptor fixtures."""
import hashlib
import io
from pathlib import Path
import zipfile


class ForwardOnlyOutput(io.BytesIO):
    def seek(self, offset, whence=0):
        raise io.UnsupportedOperation("nonseekable output")


def main():
    root = Path(__file__).resolve().parent
    data = (root / "fixtures" / "payload.bin").read_bytes()
    for zip64, name in [(False, "python-bzip2-descriptor.zip"), (True, "python-bzip2-zip64-descriptor.zip")]:
        target = ForwardOnlyOutput()
        with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_BZIP2, compresslevel=1) as archive:
            with archive.open("payload.bin", "w", force_zip64=zip64) as member:
                member.write(data)
        packed = target.getvalue()
        if not packed[6] & 8:
            raise RuntimeError("The ZIP writer did not use a data descriptor")
        with zipfile.ZipFile(io.BytesIO(packed)) as archive:
            if archive.read("payload.bin") != data:
                raise RuntimeError("The ZIP member's bytes changed")
        (root / name).write_bytes(packed)
        print(f"{hashlib.sha256(packed).hexdigest()}  {name}")


if __name__ == "__main__":
    main()
