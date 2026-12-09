#!/usr/bin/env python3
"""Check that public classes in OfficeIMO packages are sealed unless something derives from them.

Sealing a class later is a breaking change, unsealing it is not, so public classes in packable
projects under Sources/ start sealed. A public class that is not sealed, static or abstract
passes only when:

  * a class or record in the repository (Sources/ or PowerShell/) derives from it, or
  * it is listed in OPEN_BY_DESIGN below with the reason it is an extension point.

Partial classes count as sealed when any of their declarations in the project is sealed.
Derived types are matched by simple name, so the check reads sources only and needs no build.
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path

# Public classes that stay open with nothing in the repository deriving from them.
OPEN_BY_DESIGN = {
    "OfficeIMO.MarkdownRenderer.Wpf": {
        "MarkdownView": "WPF control that applications derive from to customise rendering.",
    },
}

SKIPPED_DIRECTORIES = {"bin", "obj", ".git", "node_modules"}
TEST_PROJECT = re.compile(r"\.(Tests|Benchmarks?|AotSmoke)(\.|$)")
NOT_PACKABLE = re.compile(r"<IsPackable>\s*false\s*</IsPackable>", re.IGNORECASE)
COMMENTS = re.compile(r"//[^\n]*|/\*.*?\*/", re.DOTALL)
CLASS_DECLARATION = re.compile(
    r"^[ \t]*(?:\[[^\]\n]*\][ \t]*)*"
    r"(?P<modifiers>(?:(?:public|internal|protected|private|static|sealed|abstract|partial|unsafe|new|file)\s+)*)"
    r"(?:class|record(?!\s+struct))\s+(?P<name>\w+)",
    re.MULTILINE,
)
BASE_LIST = re.compile(
    r"\b(?:class|record)\s+\w+(?:\s*<[^>{]*>)?(?:\s*\((?:[^()]|\([^()]*\))*\))?\s*:\s*(?P<bases>[^{;]+?)(?=\bwhere\b|\{|;)",
    re.DOTALL,
)


@dataclass(frozen=True)
class OpenClass:
    project: str
    path: str
    line: int
    name: str


def source_files(directory: Path):
    for path in directory.rglob("*.cs"):
        if not SKIPPED_DIRECTORIES.intersection(path.relative_to(directory).parts):
            yield path


def read_source(path: Path) -> str:
    return COMMENTS.sub(lambda m: "\n" * m.group(0).count("\n"), path.read_text(encoding="utf-8-sig", errors="ignore"))


def split_bases(bases: str):
    depth, current = 0, ""
    for character in bases:
        if character in "<(":
            depth += 1
        elif character in ">)":
            depth -= 1
        if character == "," and depth == 0:
            yield current
            current = ""
        else:
            current += character
    yield current


def derived_names(root: Path) -> set[str]:
    names: set[str] = set()
    for folder in ("Sources", "PowerShell"):
        if not (root / folder).is_dir():
            continue
        for path in source_files(root / folder):
            for match in BASE_LIST.finditer(read_source(path)):
                for base in split_bases(match.group("bases")):
                    base = re.split(r"[<(]", base.strip(), maxsplit=1)[0].strip()
                    if base:
                        names.add(base.split(".")[-1])
    return names


def packable_projects(root: Path):
    for project in sorted((root / "Sources").glob("*/*.csproj")):
        if TEST_PROJECT.search(project.stem):
            continue
        if NOT_PACKABLE.search(project.read_text(encoding="utf-8-sig", errors="ignore")):
            continue
        yield project.stem, project.parent


def open_classes(root: Path) -> list[OpenClass]:
    derived = derived_names(root)
    found: list[OpenClass] = []
    for project, directory in packable_projects(root):
        closed: set[str] = set()
        candidates: list[OpenClass] = []
        for path in source_files(directory):
            text = read_source(path)
            for match in CLASS_DECLARATION.finditer(text):
                modifiers = set(match.group("modifiers").split())
                name = match.group("name")
                if modifiers & {"static", "sealed", "abstract"}:
                    closed.add(name)
                elif "public" in modifiers:
                    line = text.count("\n", 0, match.start("name")) + 1
                    candidates.append(OpenClass(project, path.relative_to(root).as_posix(), line, name))
        allowed = OPEN_BY_DESIGN.get(project, {})
        seen: set[str] = set()
        for candidate in candidates:
            if candidate.name in closed or candidate.name in derived or candidate.name in allowed or candidate.name in seen:
                continue
            seen.add(candidate.name)
            found.append(candidate)
    return found


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parent.parent)
    arguments = parser.parse_args(argv)
    found = open_classes(arguments.root)
    for item in found:
        print(f"{item.path}:{item.line}: public class {item.name} in {item.project} is not sealed and nothing derives from it.")
    if found:
        print(
            "Seal these classes. If one is meant to be inherited, add it to OPEN_BY_DESIGN in "
            "Build/validate_sealed_classes.py with the reason.",
            file=sys.stderr,
        )
        return 1
    print("Public classes are sealed or have a derived type.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
