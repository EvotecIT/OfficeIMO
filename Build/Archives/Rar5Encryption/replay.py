"""Reproduce the canonical observations while preserving the original native bytes."""
import json
from pathlib import Path
import sys

from bake import DEFAULT_CASES, make_fixtures, sha
from controls import main as run_controls
from observe import main as observe, require


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def verify_frozen(corpus):
    digests = read_json(corpus / "digest-manifest.json")
    controls = read_json(corpus / "controls.json")["controls"]
    files = {f"{name}.rar": digest for name, digest in digests["archives"].items()}
    files.update(digests["plain"])
    files.update(controls)
    for name, digest in files.items():
        require(sha((corpus / name).read_bytes()) == digest, f"frozen digest changed for {name}")
    return len(files)


def normalized(corpus):
    detail = read_json(corpus / "observations.json")
    for item in detail.values():
        for header in item["headers"]:
            # Native producers may leave arbitrary contents in bytes beyond an unaligned header.
            raw_padding = bytes.fromhex(header.pop("headerPadding"))
            header["headerPaddingBytes"] = len(raw_padding)
        for member in item["members"]:
            if member["crypto"]:
                # Avoid relying on unused ciphertext tail plaintext.
                member["crypto"].pop("paddingZeros")
    recorded = read_json(corpus / "controls.json")
    trials = {
        name: {key: value for key, value in item.items() if key not in ("stdout", "stderr")}
        for name, item in recorded["unrar"].items()
    }
    independent = {
        name: {key: value for key, value in item.items() if key != "stderr"}
        for name, item in recorded["7zz"].items()
    }
    return {"wire": detail, "nativeControls": trials, "independentReads": independent}


def main(frozen, fresh, sevenzip):
    require(fresh != frozen and not fresh.exists(), "choose a new scratch output directory")
    count = verify_frozen(frozen)
    make_fixtures(fresh)
    observe(fresh)
    run_controls(fresh, sevenzip)
    expected = normalized(frozen)
    observed = normalized(fresh)
    require(expected == observed, "fresh normalized native and independent evidence differs")
    produced = read_json(fresh / "digest-manifest.json")["archives"]
    reference = read_json(frozen / "digest-manifest.json")["archives"]
    encrypted = {name for name, protection, *_ in DEFAULT_CASES if protection != "clear"}
    clear = {name for name, protection, *_ in DEFAULT_CASES if protection == "clear"}
    require(len(encrypted) == 8 and len(clear) == 2 and reference.keys() == produced.keys() == (encrypted | clear),
            "fixture manifest does not describe the expected eight encrypted and two clear cases")
    different = sorted(name for name in encrypted if reference[name] != produced[name])
    unchanged = sorted(encrypted - set(different))
    require(not unchanged, f"fresh encrypted fixtures reused original bytes: {', '.join(unchanged)}")
    clear_differences = sorted(name for name in clear if reference[name] != produced[name])
    (fresh / "replay-result.json").write_text(json.dumps({
        "verifiedFrozenSha256": count,
        "regeneratedEncryptedArchives": different,
        "clearControlsWithDifferentBytes": clear_differences,
        "normalizedEvidenceMatches": True,
    }, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    print(f"Verified {count} frozen artifact hashes and freshly reproduced all normalized observations")


if __name__ == "__main__":
    require(sys.flags.optimize == 0 and len(sys.argv) == 4,
            "supply frozen corpus directory, new output directory and pinned 7zz binary without Python optimization")
    main(*(Path(value).absolute() for value in sys.argv[1:]))
