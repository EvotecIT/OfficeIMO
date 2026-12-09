#!/usr/bin/env python3
"""Check that public classes in OfficeIMO packages are sealed unless something derives from them.

Sealing a class later is a breaking change, unsealing it is not, so public classes in packable
projects under Sources/ start sealed. A public class that is not sealed, static or abstract
passes only when:

  * a class or record in the repository (Sources/ or PowerShell/) derives from it, or
  * it is listed in OPEN_BY_DESIGN below with the reason it is an extension point.

The check reads sources only and needs no build. Comments and string literals are ignored.
A type is identified by its namespace, containing types, name and generic arity, so partial
declarations combine only with their own type. A base type named in a declaration matches a
class when the name, arity and qualifier fit and the class's namespace is in scope where the
base is named: the enclosing namespaces, the file's using directives or a global using.
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass, field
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
PROJECT_USING = re.compile(r"<Using\s+Include=\"(?P<name>[\w.]+)\"\s*/>")
MODIFIERS = ("public", "internal", "protected", "private", "static", "sealed", "abstract",
             "partial", "unsafe", "new", "file", "readonly", "ref")
MODIFIERS_BEFORE = re.compile(r"(?:\b(?:" + "|".join(MODIFIERS) + r")\s+)*$")
TOKEN = re.compile(
    r"(?P<namespace>\bnamespace\s+(?P<ns>[\w.]+)\s*(?P<nsend>[;{]))"
    r"|(?P<using>\b(?P<global>global\s+)?using\s+(?!static\b)(?:(?P<alias>\w+)\s*=\s*)?(?P<target>[\w.:]+(?:<[^;]*>)?)\s*;)"
    r"|(?P<type>\b(?P<kind>class|interface|struct|enum|record(?:\s+(?:class|struct))?)\s+(?P<name>@?\w+)"
    r"\s*(?P<generics><(?:[^<>]|<[^<>]*>)*>)?)"
    r"|(?P<open>\{)|(?P<close>\})"
)


@dataclass(frozen=True)
class TypeId:
    namespace: str
    containers: tuple[str, ...]
    name: str
    arity: int

    @property
    def prefix(self) -> str:
        return ".".join(part for part in (self.namespace, *self.containers) if part)


@dataclass
class Declaration:
    identity: TypeId
    modifiers: set[str]
    effectively_public: bool
    is_class: bool
    path: Path
    line: int


@dataclass(frozen=True)
class BaseReference:
    qualifier: str
    name: str
    arity: int
    scopes: frozenset[str]
    aliases: tuple[tuple[str, str], ...]


@dataclass
class OpenClass:
    project: str
    path: str
    line: int
    name: str


@dataclass
class SourceFile:
    declarations: list[Declaration] = field(default_factory=list)
    bases: list[BaseReference] = field(default_factory=list)


def source_files(directory: Path):
    for path in directory.rglob("*.cs"):
        if not SKIPPED_DIRECTORIES.intersection(path.relative_to(directory).parts):
            yield path


LITERAL_START = re.compile(r"//|/\*|'|[$@]{0,3}\"")
QUOTES = re.compile(r"\"+")
STRING_END = {
    False: re.compile(r'(?:[^"\\\n]|\\.)*(?:"|$)', re.MULTILINE),
    True: re.compile(r'(?:[^"]|"")*(?:"|\Z)'),
}
CHAR_END = re.compile(r"(?:[^'\\\n]|\\.)*(?:'|$)", re.MULTILINE)


def mask(text: str) -> str:
    """Blank out comments, strings and character literals, keeping newlines and positions."""
    pieces: list[str] = []
    position = 0
    length = len(text)
    while True:
        match = LITERAL_START.search(text, position)
        if not match:
            pieces.append(text[position:])
            break
        start, token = match.start(), match.group(0)
        if token == "//":
            end = text.find("\n", start)
            end = length if end < 0 else end
        elif token == "/*":
            end = text.find("*/", start + 2)
            end = length if end < 0 else end + 2
        elif token == "'":
            end = CHAR_END.match(text, start + 1).end()
        else:
            quote = start + len(token) - 1
            quotes = len(QUOTES.match(text, quote).group(0))
            if quotes >= 3:
                end = text.find('"' * quotes, quote + quotes)
                end = length if end < 0 else end + quotes
            else:
                end = STRING_END["@" in token].match(text, quote + 1).end()
        pieces.append(text[position:start])
        pieces.append(re.sub(r"[^\n]", " ", text[start:end]))
        position = end
    return "".join(pieces)


def split_top_level(text: str):
    depth, current = 0, ""
    for character in text:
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


def arity_of(generics: str | None) -> int:
    if not generics:
        return 0
    return sum(1 for _ in split_top_level(generics.strip()[1:-1]))


def skip_balanced(text: str, index: int, opening: str, closing: str) -> int:
    depth = 0
    while index < len(text):
        if text[index] == opening:
            depth += 1
        elif text[index] == closing:
            depth -= 1
            if depth == 0:
                return index + 1
        index += 1
    return index


def base_list(text: str, index: int) -> tuple[str, int]:
    """Read past an optional primary constructor and return the base list and where the body starts."""
    while index < len(text) and text[index].isspace():
        index += 1
    if index < len(text) and text[index] == "(":
        index = skip_balanced(text, index, "(", ")")
    end = index
    while end < len(text) and text[end] not in "{;":
        end += 1
    header = text[index:end]
    header = re.split(r"\bwhere\b", header, maxsplit=1)[0].strip()
    return (header[1:] if header.startswith(":") else ""), end


def parse(path: Path, global_usings: set[str]) -> SourceFile:
    text = mask(path.read_text(encoding="utf-8-sig", errors="ignore"))
    result = SourceFile()
    usings: set[str] = set()
    aliases: dict[str, str] = {}
    file_namespace = ""
    stack: list[tuple[str, object]] = []  # ("namespace", name) / ("type", Declaration) / ("block", None)
    pending: tuple[str, object] | None = None

    def namespaces() -> list[str]:
        names = [file_namespace] if file_namespace else []
        names += [value for kind, value in stack if kind == "namespace"]
        return names

    def current_namespace() -> str:
        return ".".join(namespaces())

    def containers() -> list[Declaration]:
        return [value for kind, value in stack if kind == "type"]

    for match in TOKEN.finditer(text):
        if match.group("namespace"):
            if match.group("nsend") == ";":
                file_namespace = match.group("ns")
            else:
                stack.append(("namespace", match.group("ns")))
        elif match.group("using"):
            target = match.group("target").replace("global::", "")
            if match.group("alias"):
                aliases[match.group("alias")] = target
            elif match.group("global"):
                global_usings.add(target)
            else:
                usings.add(target)
        elif match.group("type"):
            modifiers = set(MODIFIERS_BEFORE.search(text, max(0, match.start() - 200), match.start()).group(0).split())
            kind = match.group("kind").split()[0]
            outer = containers()
            visible = "public" in modifiers and all(item.effectively_public for item in outer)
            declaration = Declaration(
                TypeId(current_namespace(), tuple(f"{c.identity.name}`{c.identity.arity}" if c.identity.arity else c.identity.name for c in outer),
                       match.group("name").lstrip("@"), arity_of(match.group("generics"))),
                modifiers, visible, kind in ("class", "record") and "struct" not in match.group("kind"),
                path, text.count("\n", 0, match.start("name")) + 1)
            result.declarations.append(declaration)
            if declaration.is_class:
                bases, _ = base_list(text, match.end())
                scope = set()
                parts = current_namespace().split(".") if current_namespace() else []
                for size in range(len(parts) + 1):
                    scope.add(".".join(parts[:size]))
                prefix = declaration.identity.prefix
                scope.add(f"{prefix}.{declaration.identity.name}" if prefix else declaration.identity.name)
                for container in outer:
                    scope.add(".".join(p for p in (container.identity.prefix, container.identity.name) if p))
                for base in split_top_level(bases):
                    base = base.strip().replace("global::", "")
                    found = re.match(r"([\w.]+?)(?:\s*(<.*>))?\s*(?:\(.*)?$", base, re.DOTALL)
                    if not found:
                        continue
                    qualified, generics = found.group(1), found.group(2)
                    qualifier, _, name = qualified.rpartition(".")
                    result.bases.append(BaseReference(qualifier, name, arity_of(generics),
                                                      frozenset(scope | usings), tuple(aliases.items())))
            pending = ("type", declaration)
        elif match.group("open"):
            if pending is not None:
                stack.append(pending)
                pending = None
            else:
                stack.append(("block", None))
        elif match.group("close"):
            if stack:
                stack.pop()
    return result


def derives(candidate: TypeId, reference: BaseReference, global_usings: set[str]) -> bool:
    if reference.name != candidate.name or reference.arity != candidate.arity:
        aliases = dict(reference.aliases)
        target = aliases.get(reference.name) if not reference.qualifier else None
        if not target:
            return False
        qualifier, _, name = re.sub(r"<.*", "", target).rpartition(".")
        if name != candidate.name:
            return False
        return qualifier == candidate.prefix
    prefix = candidate.prefix
    if reference.qualifier:
        qualifier = dict(reference.aliases).get(reference.qualifier, reference.qualifier)
        if prefix == qualifier or prefix.endswith("." + qualifier):
            return True
        return any(f"{scope}.{qualifier}" == prefix for scope in reference.scopes if scope)
    return prefix in reference.scopes or prefix in global_usings


def packable_projects(root: Path):
    for project in sorted((root / "Sources").glob("*/*.csproj")):
        if TEST_PROJECT.search(project.stem):
            continue
        if NOT_PACKABLE.search(project.read_text(encoding="utf-8-sig", errors="ignore")):
            continue
        yield project.stem, project.parent


def open_classes(root: Path) -> list[OpenClass]:
    global_usings: set[str] = set()
    for pattern in ("Sources/**/*.csproj", "Sources/**/*.props", "*.props", "PowerShell/**/*.csproj"):
        for project in root.glob(pattern):
            if not SKIPPED_DIRECTORIES.intersection(project.relative_to(root).parts):
                global_usings.update(m.group("name") for m in PROJECT_USING.finditer(project.read_text(encoding="utf-8-sig", errors="ignore")))

    parsed: dict[Path, SourceFile] = {}
    for folder in ("Sources", "PowerShell"):
        if (root / folder).is_dir():
            for path in source_files(root / folder):
                parsed[path] = parse(path, global_usings)
    references = [reference for source in parsed.values() for reference in source.bases]
    by_project: dict[str, list[SourceFile]] = {}
    sources = root / "Sources"
    for path, source in parsed.items():
        if path.is_relative_to(sources):
            by_project.setdefault(path.relative_to(sources).parts[0], []).append(source)

    found: list[OpenClass] = []
    for project, directory in packable_projects(root):
        declarations = [d for source in by_project.get(directory.name, []) for d in source.declarations]
        closed = {d.identity for d in declarations if d.modifiers & {"static", "sealed", "abstract"}}
        allowed = OPEN_BY_DESIGN.get(project, {})
        seen: set[TypeId] = set()
        for declaration in declarations:
            identity = declaration.identity
            if not declaration.is_class or not declaration.effectively_public or identity in closed or identity in seen:
                continue
            seen.add(identity)
            if identity.name in allowed and not identity.containers:
                continue
            if any(derives(identity, reference, global_usings) for reference in references):
                continue
            found.append(OpenClass(project, declaration.path.relative_to(root).as_posix(), declaration.line, identity.name))
    return found


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parent.parent)
    arguments = parser.parse_args(argv)
    found = open_classes(arguments.root.resolve())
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
