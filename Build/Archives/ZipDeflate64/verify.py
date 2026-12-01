#!/usr/bin/env python3
"""Check manifest files, asserted interoperability and strict envelope controls."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
import struct
import zlib

from replay import DD_SIGNATURE, read_layout

if not __debug__:
    raise SystemExit("The replay verifier requires validation assertions to be enabled.")
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument("fixtures", type=Path)
folder = parser.parse_args().fixtures
layouts = json.loads((folder / "layouts.json").read_text())
outcomes = json.loads((folder / "oracles.json").read_text())
commands = json.loads((folder / "commands.json").read_text())
native = json.loads((folder / "native-evidence.json").read_text())
assert len(layouts) == len(outcomes) == 60 and len(commands) == 249

manifest_files = []
for line in (folder / "SHA256SUMS").read_text().splitlines():
    digest, filename = line.split("  ", 1)
    assert sha256((folder / filename).read_bytes()).hexdigest() == digest, filename
    manifest_files.append(filename)
assert len(manifest_files) == 71

def assert_test_status(filename, expected_7zip, expected_unzip):
    case = outcomes[filename]
    assert (case["7zip_test"]["exit"], case["unzip_test"]["exit"]) == (expected_7zip, expected_unzip), filename


for tag, record in layouts.items():
    wire = (folder / tag).read_bytes()
    assert read_layout(wire) == record, tag
    result = outcomes[tag]
    if result["expected_profile"] != "admit":
        continue
    for tool in ("7zip", "unzip"):
        assert result[tool + "_test"]["exit"] == 0, (tag, tool)
        extraction = result[tool + "_extract"]
        assert extraction["exit"] == 0 and extraction["matches"], (tag, tool)
        assert extraction["stdout_bytes"] == result["expected_decoded_bytes"], (tag, tool)
        assert extraction["stdout_sha256"] == result["expected_decoded_sha256"], (tag, tool)
    assert record["local_method"] == record["central_method"], tag
    assert record["local_flags"] == record["central_flags"], tag
    assert record["local_name_hex"] == record["central_name_hex"], tag
    assert record["declared_expanded"] == result["expected_decoded_bytes"], tag
    assert record["central_crc"] == result["expected_decoded_crc"], tag
    tail = bytes.fromhex(record["after_packed_before_central"])
    if record["central_flags"] & 8:
        wide = "zip64" in tag
        values = struct.pack("<IQQ" if wide else "<III",
                             int(record["central_crc"], 16), record["declared_packed"], record["declared_expanded"])
        signed = "unsigned" not in tag
        assert tail == (struct.pack("<I", DD_SIGNATURE) if signed else b"") + values, tag
    else:
        assert not tail, tag

for level in (1, 3, 5, 7, 9):
    record = layouts[f"native-level-{level}.zip"]
    assert record["central_method"] == 9 and record["central_version"] == 21
    assert record["central_flags"] == 0 and record["central_crc"] == "d8c6789b"
assert native["native_zip_raw_equals_prior_7z_raw"] and native["native_crc_matches_source"]
assert native["native_zip_raw_sha256"] == native["legacy_raw_sha256"] == "689bb06bb6a71f39d75c72bb4abdb22482b7d33122c6ffa9f402b97ac29de0d6"
assert zlib.crc32((folder / "descriptor-crc-marker-proof.bin").read_bytes()) == DD_SIGNATURE

for base in ("trailing-zero", "trailing-junk", "trailing-second-stream"):
    assert_test_status(base + ".zip", 2, 0)
    assert_test_status(base + "-descriptor.zip", 2, 0)
assert_test_status("truncated-last-packed-byte.zip", 2, 0)
for label in ("bad-descriptor-crc", "bad-descriptor-packed", "bad-descriptor-raw"):
    assert_test_status(label + ".zip", 0, 0)
for label in ("bad-crc", "empty-no-packed-stream", "empty-with-literal-packed"):
    assert_test_status(label + ".zip", 2, 2)
for label in ("bad-descriptor-missing", "bad-descriptor-truncated"):
    assert_test_status(label + ".zip", 0, 12)
positive_count = sum(row["expected_profile"] == "admit" for row in outcomes.values())
assert positive_count == 31
print(f"{len(manifest_files)} hashes, {len(layouts)} ZIP layouts, {positive_count} positive cases, {len(commands)} command observations")
