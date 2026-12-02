#!/usr/bin/env python3
"""Verify retained original legacy RAR fixtures with the native RAR and 7-Zip readers."""
import argparse
import hashlib
from pathlib import Path
import subprocess


FULL = (105600, "3198d9143bc8deede4df4fd034d55db0dd6c6dc11fe96303b77c50250a536b66")
SHORT = (71, "e08cffd7a015ccf0586157a37536c5aebad1a6696238aa4baac41dfd1cb9472d")
CASES = {
    "stored-290.rar": {"FULL.BIN": FULL},
    "extended-time-624.rar": {
        "FULL.BIN": (19, "a2b66ac5438b30f91c3a5a97c032a33c48c97a9332f0c13b15191c14d0e154af"),
    },
    "executable-624.rar": {
        "MODE.BIN": (15, "528b1763f3bdd69f5f97ae960a2f22b0daa1fca92fc60909c696da3cc07b8d12"),
    },
    "split/vol.part1.rar": {"FULL.BIN": FULL},
    "dos/VOL.RAR": {
        "A.BIN": (32711, "e11c7e74bc49bfba7de4e4334ce77ef45349d4acdb40c57b736cacdf99d4036a"),
        "B.BIN": SHORT,
    },
    "border/border.part1.rar": {
        "A.BIN": (32691, "34c1a80727ae15dffe7561e73507e4e006e6799867fbb66e273b6deeecee2588"),
        "B.BIN": SHORT,
    },
    "compressed-624.rar": {
        "TEXT.TXT": (114688, "148542409a867b58b5764e7957ae693db6cb6a461ed6e1cee191cd650427f6b9"),
    },
    "literal-v29/alphabet-8.rar": {
        "PAYLOAD.BIN": (65, "bb6717164a9c569e7b3bf29fcabb9384e7675a8fa588117aef009c8f61d524e0"),
    },
    "literal-v29/alphabet-16.rar": {
        "PAYLOAD.BIN": (257, "f080e2ffdc0b75f8a104c9044ef9a1371ba3ccf2889fb084b87b4e7bdb115584"),
    },
    "literal-v29/alphabet-24.rar": {
        "PAYLOAD.BIN": (577, "e148df693de468d6df7956fe965038b5ba00275dd257bb53b01d46a7d4a82f68"),
    },
    "literal-v29/alphabet-32.rar": {
        "PAYLOAD.BIN": (1025, "8a940c957e7dc395b52a201a8c2ba0af19b37afd36942645092ef1b78f9ec3e0"),
    },
    "literal-v29/alphabet-64.rar": {
        "PAYLOAD.BIN": (4097, "428a5fe3ac1a3211c621f9ce88d6eb57ddf73613215a7cf828140d0fba25afb5"),
    },
    "literal-v29/equivalent-long-repeat.rar": {
        "PAYLOAD.BIN": (257, "f080e2ffdc0b75f8a104c9044ef9a1371ba3ccf2889fb084b87b4e7bdb115584"),
    },
    "literal-v29/authored-full-byte-alphabet.rar": {
        "PAYLOAD.BIN": (516, "a9bb3bde7f02cb3e6f5997d1ef89700076712adb6411d4eef7896d380cae98c1"),
    },
    "literal-v29/independent-two-literal.rar": {
        "PAYLOAD.BIN": (410, "e0abd5a4dfcd61ac44a724cb695be66b82fe5c9f686ea17dd83f55b2d3ccbd83"),
    },
}


def sha256(data):
    return hashlib.sha256(data).hexdigest()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("fixtures", type=Path)
    parser.add_argument("--rar", type=Path, required=True)
    parser.add_argument("--seven-zip", type=Path, required=True)
    args = parser.parse_args()
    root = args.fixtures.resolve()

    manifest = (root / "SHA256SUMS").read_text(encoding="utf-8-sig").splitlines()
    for line in manifest:
        expected, name = line.split("  ", 1)
        if sha256((root / name).read_bytes()) != expected:
            raise RuntimeError(f"Fixture hash mismatch: {name}")

    tools = [(args.rar.resolve(), "p", "-cfg-", "-idq", "-p-"),
             (args.seven_zip.resolve(), "x", "-so", "-y")]
    observed = 0
    for relative, members in CASES.items():
        archive = root / relative
        for prefix in tools:
            for name, expected in members.items():
                result = subprocess.run([*prefix, archive.name, name], cwd=archive.parent,
                                        timeout=30, capture_output=True, check=True)
                if (len(result.stdout), sha256(result.stdout)) != expected:
                    raise RuntimeError(f"Reference extraction changed {relative}/{name}")
                observed += 1
    print(f"Verified {len(manifest)} archive hashes and {observed} exact reference member reads.")


if __name__ == "__main__":
    main()
