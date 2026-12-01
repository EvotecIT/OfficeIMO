"""Replay authored and producer archive sets through libarchive's explicit-volume API."""

import json
import os
from pathlib import Path
import subprocess
import sys

from wire_fixture_format import sha

ROOT = Path(__file__).resolve().parent


def read_set(wrapper, library, paths, expected):
    environment = os.environ | {
        "RAR5_EVIDENCE_LIBARCHIVE": str(library),
        "PYTHONIOENCODING": "utf-8",
    }
    command = [sys.executable, "-B", str(wrapper), *[str(path) for path in paths]]
    result = subprocess.run(command, env=environment, stdin=subprocess.DEVNULL,
                            capture_output=True, encoding="utf-8", timeout=30)
    lines = result.stdout.splitlines()
    native_version = lines[0] if lines else None
    outputs = {}
    for line in lines[1:]:
        name, size, digest = line.rsplit(" ", 2)
        outputs[name] = {"size": int(size), "sha256": digest}
    compares = {name: outputs.get(name) == wanted for name, wanted in expected.items()}
    # The fixture manifest must list every emitted header, including directories.
    exact = (result.returncode == 0 and outputs.keys() == expected.keys()
             and len(outputs) == len(lines) - 1 and all(compares.values()))
    return {"version": native_version, "exit": result.returncode, "members": outputs, "compares": compares,
            "exact": exact,
            "error": result.stderr.rstrip().splitlines()[-1] if result.stderr.strip() else ""}


def replay_library(root, library):
    wrapper = ROOT / "read_with_libarchive.py"
    evidence = {"binary": {"name": "libarchive", "sha256": sha(library.read_bytes())}, "manifests": {}}
    for kind in ("producer-three", "authored", "edges", "final-probes"):
        path = root / kind / "manifest.json"
        data = path.read_bytes()
        rows = []
        for case in json.loads(data)["sets"]:
            name = case["name"]
            if kind == "producer-three":
                paths = [root / kind / name / volume["file"] for volume in case["volumes"]]
                expected = {key: {"size": member["expected_size"], "sha256": member["expected_sha256"]}
                            for key, member in case["oracles"]["members"].items()}
            else:
                paths = [root / kind / name / volume["name"] for volume in case["archives"]]
                expected = {key: {"size": member["size"], "sha256": member["sha256"]}
                            for key, member in case["members"].items()}
            row = read_set(wrapper, library, paths, expected)
            rows.append({"name": name, **row})
            print(kind, name, row["exit"], row["exact"], row["error"], flush=True)
        evidence["manifests"][kind] = {"sha256": sha(data), "cases": rows}
    (root / "libarchive-api-manifest.json").write_text(json.dumps(evidence, indent=2) + "\n", encoding="utf-8")
