"""Select PR contracts from tracked project references, conservatively on unknown inputs.

No packages are restored or MSBuild code executed during selection. Conditional
references are included so a platform-specific consumer cannot be silently lost.
"""
import argparse
import fnmatch
import json
import math
import os
from pathlib import Path
import re
import subprocess
import xml.etree.ElementTree as ET


def windows_shards(rows, seconds):
    """Balance selected contracts; the original rows remain the coverage inventory."""
    if not rows:
        return [{"name": "none", "projects": []}]
    if len({r["name"] for r in rows}) != len(rows) or len({r["project"] for r in rows}) != len(rows):
        raise ValueError("Windows contracts must have unique names and projects")
    weights = {r["name"]: seconds.get(r["name"], 180) for r in rows}
    if any(not isinstance(w, (int, float)) or not math.isfinite(w) or w <= 0 for w in weights.values()):
        raise ValueError("Windows shard estimates must be positive finite seconds")
    shards = [{"name": f"Shard-{i + 1:02}", "projects": [], "estimated_seconds": 0}
              for i in range(min(11, len(rows)))]
    for row in sorted(rows, key=lambda r: (-weights[r["name"]], r["name"])):
        shard = min(shards, key=lambda s: (s["estimated_seconds"], s["name"]))
        shard["projects"].append(row)
        shard["estimated_seconds"] += weights[row["name"]]
    return shards


def tracked(root):
    return subprocess.check_output(["git", "ls-files", "-z"], cwd=root).decode().split("\0")[:-1]


def project_graph(root, files):
    projects = {p: set() for p in files if p.endswith(".csproj")}
    linked_inputs = {}
    for path, dependencies in projects.items():
        tree = ET.parse(root / path)
        for reference in tree.iter("ProjectReference"):
            include = reference.get("Include", "").replace("\\", "/")
            if include.startswith("$(OfficeIMORoot)"):
                include = str(root) + "/" + include.removeprefix("$(OfficeIMORoot)").lstrip("/")
            if "$" in include:  # External source overrides are not enabled in ordinary CI.
                continue
            resolved = ((root / path).parent / include).resolve().relative_to(root).as_posix()
            if resolved in projects:
                dependencies.add(resolved)
        # Linked source and fixtures are real inputs even without ProjectReference.
        for item in tree.iter():
            if item.tag not in ("Compile", "None", "Content", "EmbeddedResource", "AdditionalFiles", "Import"):
                continue
            for include in item.get("Include", item.get("Project", "")).split(";"):
                include = include.replace("\\", "/")
                if not include or "$" in include:
                    continue
                candidate = ((root / path).parent / include).resolve()
                if not candidate.is_relative_to(root):
                    continue
                pattern = candidate.relative_to(root).as_posix()
                linked_inputs.setdefault(pattern, set()).add(path)
    return projects, linked_inputs


NATIVE_AOT_WORKFLOW = ".github/workflows/dotnet-tests.yml"


def native_aot_jobs(workflow):
    """The NativeAOT jobs and the variables they share with the rest of the workflow."""
    blocks = re.split(r"^(?=\S|  [\w-]+:\s*(?:#.*)?$)", workflow, flags=re.M)
    return [block.rstrip() for block in blocks if re.match(r"env:|  aot-", block)]


def deploys_website(root, changed):
    """Whether a push with these files starts the website deployment, which builds the full site."""
    workflow = (root / ".github/workflows/deploy-website.yml").read_text()
    paths = re.search(r"^  push:\n(?:    .*\n)*?    paths:\n((?:      .*\n)+)", workflow, flags=re.M)[1]
    patterns = re.findall(r'^      - "(.+)"$', paths, flags=re.M)
    return any(fnmatch.fnmatchcase(path, pattern) for path in changed for pattern in patterns)


def select(root, changed, full=False, base=None):
    config = json.loads((root / "Build/Ci/pr-suites.json").read_text())
    files = tracked(root)
    graph, linked_inputs = project_graph(root, files)
    affected = set()
    directly_changed = set()
    wide = full
    wide_paths = []
    documentation_only = config.get("documentation_only", [])
    for path in changed:
        linked_consumers = {project for pattern, consumers in linked_inputs.items()
                            if fnmatch.fnmatchcase(path, pattern) for project in consumers}
        affected.update(linked_consumers)
        # Executable Markdown and other fixtures are inputs, regardless of suffix.
        if path.startswith(("Sources/OfficeIMO.TestAssets/", "Sources/OfficeIMO.SharedSource/")) or "/Fixtures/" in path:
            wide = True
            wide_paths.append(path)
            continue
        # Exclude known prose only after accounting for linked build inputs.
        prose = path.endswith(".md") and (path.startswith("Docs/") or Path(path).name.lower() in
                  ("readme.md", "support.md", "migration.md", "agents.md", "license.md"))
        if prose or any(fnmatch.fnmatchcase(path, pattern) for pattern in documentation_only) or path == ".gitignore":
            continue
        if path.startswith(("Website/", "Sources/OfficeIMO.JavaScript/")):
            continue
        owners = [p for p in graph if path.startswith(str(Path(p).parent).replace("\\", "/") + "/")]
        if owners:
            affected.update(owners)
            directly_changed.update(owners)
        elif path.startswith("PowerShell/"):
            # Unowned module assets run through the PowerShell suite below.
            # Linked consumers were collected before this routing decision.
            continue
        else:
            # Shared source, fixtures, build scripts, workflow and graph changes fail open.
            wide = True
            wide_paths.append(path)
    routed_tests = set(sum(config["suites"].values(), []) + sum(config["partitions"].values(), []))
    routed_tests.update(Path(row["project"]).stem for row in config["windows"])
    unmapped_tests = {Path(p).stem for p in directly_changed if Path(p).stem.endswith("Tests")} - routed_tests
    if unmapped_tests:
        raise ValueError("Test projects need an executable CI route in pr-suites.json: " + ", ".join(sorted(unmapped_tests)))
    def with_consumers(projects):
        projects = set(projects)
        while True:
            consumers = {p for p, refs in graph.items() if refs & projects}
            if consumers <= projects:
                return projects
            projects |= consumers
    matches = lambda patterns, paths=changed: any(fnmatch.fnmatchcase(path, pattern) for path in paths for pattern in patterns)
    # Workflow and CI edits fail open for hosted Linux and Windows lanes, but
    # scarce macOS lanes only follow the projects those edits actually touch.
    ci_only = wide and not full and all(matches(config.get("ci_only_inputs", []), [p]) for p in wide_paths)
    narrow = with_consumers(affected)
    affected = set(graph) if wide else narrow
    names = {Path(p).stem for p in affected}
    selected = lambda roots: bool(names.intersection(roots))
    suites = {key: selected(roots) for key, roots in config["suites"].items()}
    suites["build-matrix"] = bool(affected)
    # JavaScript asset generation has its own executable browser and consumer proof.
    suites["browser-exports"] |= any(p.startswith(("Sources/OfficeIMO.JavaScript/", "Build/BrowserExports/")) for p in changed)
    # Full website generation has its own inputs. Library correctness, browser
    # exports and package contracts run in their owning lanes; full site/API
    # regeneration still runs on publication and explicit full-ci requests.
    suites["website"] = full or any(fnmatch.fnmatchcase(path, pattern)
                                    for path in changed for pattern in config["website_inputs"])
    # Documentation adds only the roadmap, catalog data and links to the site, so a PR checks those and renders the
    # pages without the API reference. website-ci.yml builds the full site on master after the merge. The workflow
    # that holds the short check is one of its inputs, so an edit to it runs both.
    suites["website-docs"] = matches(config.get("website_docs_inputs", [])) and (
        not suites["website"] or ".github/workflows/website-ci.yml" in changed)
    suites["powershell"] |= any(p.startswith("PowerShell/") for p in changed)
    # Non-.NET lanes declare their own inputs. The selector, SDK and NuGet
    # configuration still select every one of them; full runs always do.
    shared = full or matches(config.get("shared_inputs", []))
    for key, patterns in config.get("path_suites", {}).items():
        suites[key] = shared or matches(patterns)
    # Native compilation takes hours of runner time, so a PR runs it only for the inputs of the check itself.
    # The workflow file changes often: only an edit to the NativeAOT jobs counts.
    native_aot = full or matches(config.get("native_aot_inputs", []))
    if not native_aot and NATIVE_AOT_WORKFLOW in changed:
        previous = base and subprocess.check_output(["git", "show", f"{base}:{NATIVE_AOT_WORKFLOW}"], cwd=root).decode()
        native_aot = not base or native_aot_jobs(previous) != native_aot_jobs((root / NATIVE_AOT_WORKFLOW).read_text())
    suites["native-aot"] = native_aot
    if ci_only:
        narrow_names = {Path(p).stem for p in narrow}
        for key in config.get("macos_suites", []):
            suites[key] = shared or bool(narrow_names.intersection(config["suites"][key]))
    partitions = [p for p, roots in config["partitions"].items() if selected(roots)]
    frameworks = ["net10.0"]
    ubuntu = [{"framework": f, "partition": p} for f in frameworks for p in partitions]
    windows = [row for row in config["windows"] if Path(row["project"]).stem in names]
    return {
        "full": full,
        "suites": suites,
        "ubuntu": {"include": ubuntu or [{"framework": "net10.0", "partition": "none"}]},
        "ubuntu_enabled": bool(ubuntu),
        "windows": {"include": windows or [{"name": "none", "project": "none"}]},
        "windows_shards": {"include": windows_shards(windows, config.get("windows_shard_seconds", {}))},
        "windows_enabled": bool(windows),
        "managed": bool(affected),
        "projects": sorted(affected),
        "website_deployed": deploys_website(root, changed),
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--base")
    parser.add_argument("--files", nargs="*")
    parser.add_argument("--full", action="store_true")
    parser.add_argument("--output")
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[2]
    event = json.loads(Path(os.environ["GITHUB_EVENT_PATH"]).read_text()) if os.environ.get("GITHUB_EVENT_PATH") else {}
    full = args.full or (bool(event) and "pull_request" not in event) or any(
        label["name"] == "full-ci" for label in event.get("pull_request", {}).get("labels", []))
    if args.files is not None:
        changed = args.files
    elif args.base:
        changed = subprocess.check_output(["git", "diff", "--no-renames", "--name-only", "-z", args.base, "HEAD"], cwd=root).decode().split("\0")[:-1]
    elif full:
        changed = []
    else:
        parser.error("--base or --files is required for a pull request")
    result = select(root, changed, full, args.base)
    if args.output:
        Path(args.output).write_text(json.dumps(result, indent=2) + "\n")
    print(json.dumps(result, indent=2))
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as output:
            for key, value in result.items():
                output.write(f"{key}={json.dumps(value, separators=(',', ':'))}\n")


if __name__ == "__main__":
    main()
