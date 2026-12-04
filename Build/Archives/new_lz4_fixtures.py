"""Generate LZ4 interoperability fixtures with Python's lz4.frame binding (liblz4)."""

import argparse
import hashlib
import json
import struct
from pathlib import Path

import lz4
import lz4.frame


def digest(data):
    return hashlib.sha256(data).hexdigest()


def main():
    root = Path(__file__).resolve().parents[2]
    fixtures = root / "Sources" / "OfficeIMO.Archives.Tests" / "Fixtures"
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--destination", type=Path, default=fixtures / "IndependentLz4")
    parser.add_argument("--tar", type=Path, default=fixtures / "IndependentTarWrappers" / "archive.tar")
    parser.add_argument("--tar-destination", type=Path, default=fixtures / "IndependentTarWrappers" / "archive.tar.lz4")
    args = parser.parse_args()
    args.destination.mkdir(parents=True, exist_ok=True)

    lines = "".join(f"Line {i} of the harbour log: the lighthouse is visible.\n" for i in range(260)).encode()
    noise = b"".join(hashlib.sha256(struct.pack("<I", i)).digest() for i in range(128))
    linked = b"A" * (65536 - len(noise)) + noise + noise + b"B" * (65536 - len(noise))
    manifest = {
        "producer": "Python lz4.frame using liblz4",
        "bindingVersion": lz4.__version__,
        "libraryVersion": lz4.library_version_string(),
        "files": [],
    }

    def make(path, source, **options):
        frame = lz4.frame.compress(source, block_size=lz4.frame.BLOCKSIZE_MAX64KB, **options)
        if lz4.frame.decompress(frame) != source:
            raise ValueError(f"Producer could not read back {path.name}")
        path.write_bytes(frame)
        manifest["files"].append({
            "file": path.name,
            "sha256": digest(frame),
            "decodedLength": len(source),
            "decodedSha256": digest(source),
            "options": {"block_size": "BLOCKSIZE_MAX64KB", **options},
        })
        return frame

    make(args.destination / "text.lz4", lines, store_size=True, block_checksum=True, content_checksum=True)
    raw = make(args.destination / "raw.lz4", noise, store_size=False, block_checksum=False, content_checksum=True)
    if not raw[10] & 0x80:
        raise ValueError("Expected the raw fixture to start with an uncompressed block")
    dependent = make(args.destination / "linked.lz4", linked, block_linked=True, store_size=False,
                     block_checksum=True, content_checksum=True)
    independent = lz4.frame.compress(linked, block_size=lz4.frame.BLOCKSIZE_MAX64KB, block_linked=False,
                                     store_size=False, block_checksum=True, content_checksum=True)
    if dependent[4] & 0x20 or len(independent) - len(dependent) < len(noise) // 2:
        raise ValueError("Expected a second block that uses the preceding block's history")
    make(args.tar_destination, args.tar.read_bytes(), store_size=True, block_checksum=True, content_checksum=True)
    (args.destination / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
