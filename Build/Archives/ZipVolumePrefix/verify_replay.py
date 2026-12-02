"""Check the replay against independent ZIP volume observations. Python 3.10+."""
import argparse
import gzip
from hashlib import sha256
import json
from pathlib import Path, PurePosixPath


def digest(data):
    return sha256(data).hexdigest()


def read_report(path):
    opener = gzip.open if path.suffix == ".gz" else open
    with opener(path, "rt", encoding="utf-8") as source:
        report = json.load(source)
    tools = {PurePosixPath(key.replace("\\", "/")).name: value for key, value in report["tools"].items()}
    if len(tools) != len(report["tools"]):
        raise ValueError("Oracle report has ambiguous tool names")
    report["tools"] = tools
    return report


def timestamp_replacements(run, records):
    replacements = {}
    for reference in records:
        name = reference["path"]
        archive = (run / name).read_bytes()
        canonical = bytearray(archive)
        for offset in reference["dosTimestampOffsets"]:
            local = archive[offset - 10:offset - 6] == b"PK\x03\x04"
            central = archive[offset - 12:offset - 8] == b"PK\x01\x02"
            if not (local or central):
                raise ValueError(f"{name}: expected a local or central timestamp at byte {offset}")
            canonical[offset:offset + 4] = bytes(4)
        if digest(canonical) != reference["canonicalSha256"]:
            raise ValueError(f"{name}: bytes outside the DOS timestamp fields changed")
        recorded_hash = reference["referenceSha256"]
        actual_hash = digest(archive)
        if recorded_hash in replacements and replacements[recorded_hash] != actual_hash:
            raise ValueError(f"{name}: copies of the same native archive have different timestamps")
        replacements[recorded_hash] = actual_hash
    return replacements


def replace_digests(value, replacements):
    if isinstance(value, dict):
        return {key: replace_digests(item, replacements) for key, item in value.items()}
    if isinstance(value, list):
        return [replace_digests(item, replacements) for item in value]
    if isinstance(value, str):
        return replacements.get(value, value)
    return value


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path, help="replay output, alongside the generated archives")
    args = parser.parse_args()
    evidence = Path(__file__).resolve().parent / "evidence"
    records = json.loads((evidence / "dos-timestamps.json").read_text(encoding="utf-8"))
    replacements = timestamp_replacements(args.report.resolve().parent, records)
    expected = replace_digests(read_report(evidence / "observations.json.gz"), replacements)
    actual = read_report(args.report)
    if actual != expected:
        differing = sorted(key for key in actual["cases"].keys() | expected["cases"].keys()
                           if actual["cases"].get(key) != expected["cases"].get(key))
        raise ValueError(f"Native tool, payload or observation mismatch; differing case groups: {differing}")
    cases = actual["cases"]
    print(f"Verified {len(cases)} case groups and {len(cases['entrypoints'])} entrypoint observations.")
    print(f"Verified known DOS timestamp locations in {len(records)} archive parts and normalized archives.")


if __name__ == "__main__":
    main()
