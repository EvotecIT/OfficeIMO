"""Rebuild the method 93 fixture with CPython 3.14 or later."""

from pathlib import Path
import zipfile


def main():
    fixture = Path(__file__).with_name("python-zstandard.zip")
    payload = b"Verified archive payload: editor and reader interop.\n" * 113
    payload += bytes(range(256)) * 12
    with zipfile.ZipFile(fixture, "w", compression=zipfile.ZIP_ZSTANDARD, compresslevel=3) as archive:
        archive.writestr(zipfile.ZipInfo("compressed.txt"), payload,
                         compress_type=zipfile.ZIP_ZSTANDARD, compresslevel=3)
        archive.writestr(zipfile.ZipInfo("empty.txt"), b"", compress_type=zipfile.ZIP_ZSTANDARD)
    with zipfile.ZipFile(fixture) as archive:
        assert archive.testzip() is None


if __name__ == "__main__":
    main()
