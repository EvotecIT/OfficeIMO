"""Reproduce the pinned RAR5 solid and volume evidence in a new scratch directory."""

import argparse
import json
from pathlib import Path
import sys

sys.dont_write_bytecode = True

HERE = Path(__file__).resolve().parent
REPOSITORY = HERE.parents[2]
sys.path.insert(0, str(HERE.parent / "Rar5Fixtures"))

from author import generate_authored, solid_vectors, split_vectors
from edge_followup import candidates
from final_probes import cases
from produce import generate_producer
from replay_api import replay_library
from wire_fixture_format import sha


def verify_hash(path, expected):
    actual = sha(path.read_bytes())
    if actual != expected:
        raise ValueError(f"{path}: SHA-256 {actual}, expected {expected}")


def verify_evidence(scratch, expected):
    actual_names = {path.relative_to(scratch).as_posix()
                    for path in scratch.rglob("*") if path.is_file()}
    if actual_names != expected.keys():
        missing = sorted(expected.keys() - actual_names)
        extra = sorted(actual_names - expected.keys())
        raise ValueError(f"Evidence file set differs. Missing {missing}. Unexpected {extra}.")
    for relative, digest in expected.items():
        verify_hash(scratch / relative, digest)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--scratch", type=Path, required=True, help="a new directory outside the checkout")
    parser.add_argument("--rar", type=Path, required=True, help="RAR 7.23 Linux x64 executable")
    parser.add_argument("--bsdtar", type=Path, required=True, help="Windows bsdtar 3.8.9 executable")
    parser.add_argument("--seven-zip", type=Path, required=True, help="7-Zip 26.06 Linux x64 executable")
    parser.add_argument("--libarchive", type=Path, required=True, help="libarchive 3.7.2 shared library")
    options = parser.parse_args()
    if not __debug__:
        parser.error("Replay requires Python assertions. Remove -O and unset PYTHONOPTIMIZE.")

    reference = json.loads((HERE / "reference-sha256.json").read_text(encoding="utf-8"))
    try:
        paths = {tool: getattr(options, tool).resolve(strict=True) for tool in reference["tools"]}
        for tool, digest in reference["tools"].items():
            verify_hash(paths[tool], digest)
        scratch = options.scratch.resolve()
        if scratch.is_relative_to(REPOSITORY):
            raise ValueError("Scratch directory must be outside the repository checkout")
        scratch.mkdir()
    except (OSError, ValueError) as error:
        parser.error(str(error))

    rar = paths["rar"]
    bsdtar = paths["bsdtar"]
    seven_zip = paths["seven_zip"]
    generate_producer(scratch / "producer", rar, bsdtar)
    generate_producer(scratch / "producer-three", rar, bsdtar, seven_zip)
    generate_authored(scratch / "authored", (*split_vectors(), *solid_vectors()), rar, bsdtar, seven_zip)
    generate_authored(scratch / "edges", candidates(scratch), rar, bsdtar, seven_zip)
    generate_authored(scratch / "final-probes", cases(scratch), rar, bsdtar, seven_zip)
    replay_library(scratch, paths["libarchive"])
    verify_evidence(scratch, reference["files"])
    print(f"Verified {len(reference['files'])} archive and manifest hashes in {scratch}")


if __name__ == "__main__":
    main()
