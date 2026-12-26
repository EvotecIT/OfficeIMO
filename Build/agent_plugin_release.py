"""Prepare and publish the agent plugin and MCP Registry entry of a published OfficeIMO release.

The release tag names the version. PowerForge writes that version into the working tree while it builds, so the
tagged commit can still hold the previous one. `stamp` applies the same version bindings to a checkout of the tag.
`packages` waits until NuGet serves the tool and its platform packages, which takes from ten minutes to
well over half an hour after a push. `registry` publishes the MCP Registry entry unless the same entry is already there.
"""

import argparse
import json
from pathlib import Path
import re
import subprocess
import sys
import time
from urllib.error import HTTPError, URLError
from urllib.parse import quote
from urllib.request import Request, urlopen
from xml.etree import ElementTree
from zipfile import ZipFile


PACKAGE = "OfficeIMO.Tool"
NUGET = "https://api.nuget.org/v3-flatcontainer"
REGISTRY = "https://registry.modelcontextprotocol.io/v0.1/servers"


def release_version(tag):
    match = re.fullmatch(r"OfficeIMO(?:\.Tool)?-v(\d+\.\d+\.\d+)", tag)
    if not match:
        raise ValueError(f"{tag} is not an OfficeIMO-v<version> or OfficeIMO.Tool-v<version> release tag")
    return match[1]


def stamp(root, version):
    """Applies the tool's version bindings from Build/project.build.json, as the release build does."""
    config = json.loads((root / "Build/project.build.json").read_text(encoding="utf-8-sig"))
    bindings = [binding for binding in config["VersionBindings"] if binding["Project"] == PACKAGE]
    if not bindings:
        raise ValueError(f"Build/project.build.json has no version bindings for {PACKAGE}")
    changed = []
    for binding in bindings:
        path = root / binding["Path"]
        before = path.read_bytes().decode("utf-8")
        after, count = re.subn(binding["Pattern"], version, before)
        if count == 0:
            raise ValueError(f"The version binding for {binding['Path']} matches nothing")
        if after != before:
            path.write_bytes(after.encode("utf-8"))
            changed.append(binding["Path"])
    return changed


def request(url, method="GET"):
    """Returns the response body, or None when the server answers 404."""
    for attempt in range(6):
        try:
            with urlopen(Request(url, method=method, headers={"User-Agent": "OfficeIMO-release"}), timeout=60) as response:
                return response.read()
        except HTTPError as error:
            if error.code == 404:
                return None
            if error.code < 500 and error.code not in (408, 429) or attempt == 5:
                raise
        except (URLError, TimeoutError, ConnectionError):
            if attempt == 5:
                raise
        time.sleep(5 * 2 ** attempt)


def package_url(identifier, version):
    name = identifier.lower()
    return f"{NUGET}/{name}/{version}/{name}.{version}.nupkg"


def platform_packages(package):
    """Lists the packages that hold the program for each platform. Tools up to 3.6.2 ship as one package."""
    with ZipFile(package) as archive:
        settings = [name for name in archive.namelist() if name.endswith("/DotnetToolSettings.xml")]
        if not settings:
            raise ValueError(f"{PACKAGE} is not a .NET tool package")
        document = ElementTree.fromstring(archive.read(settings[0]))
    return [element.attrib["Id"] for element in document.iter() if element.tag.endswith("RuntimeIdentifierPackage")]


def wait_until_visible(urls, deadline, probe=request, clock=time.monotonic, sleep=time.sleep):
    missing = list(urls)
    while True:
        missing = [url for url in missing if probe(url, "HEAD") is None]
        if not missing:
            return
        if clock() >= deadline:
            raise TimeoutError("NuGet still does not serve: " + ", ".join(missing))
        print(f"Waiting for NuGet: {len(missing)} not visible yet", flush=True)
        sleep(60)


def packages(version, output, minutes):
    # Both waits share one limit, so they end before the workflow job does.
    deadline = time.monotonic() + minutes * 60
    output.mkdir(parents=True, exist_ok=True)
    main = output / f"{PACKAGE}.{version}.nupkg"
    # The Registry reads the ownership marker from the README address.
    wait_until_visible([package_url(PACKAGE, version), f"{NUGET}/{PACKAGE.lower()}/{version}/readme"], deadline)
    main.write_bytes(request(package_url(PACKAGE, version)))
    platforms = platform_packages(main)
    wait_until_visible([package_url(identifier, version) for identifier in platforms], deadline)
    for identifier in platforms:
        (output / f"{identifier}.{version}.nupkg").write_bytes(request(package_url(identifier, version)))


def without_defaults(value):
    """The Registry leaves out false and empty values when it returns an entry."""
    if isinstance(value, dict):
        return {key: without_defaults(item) for key, item in value.items() if item not in (None, False, "", [], {})}
    if isinstance(value, list):
        return [without_defaults(item) for item in value]
    return value


def registry_entry(server):
    body = request(f"{REGISTRY}/{quote(server['name'], safe='')}/versions/{quote(server['version'], safe='')}")
    return None if body is None else json.loads(body)["server"]


def is_published(server, entry):
    if entry is None:
        return False
    if without_defaults(entry) != without_defaults(server):
        raise ValueError(f"The MCP Registry already lists {server['name']} {server['version']} with different contents")
    return True


def registry(server_path, publisher, read_entry=registry_entry, run=subprocess.run, sleep=time.sleep):
    server = json.loads(server_path.read_text(encoding="utf-8"))
    label = f"{server['name']} {server['version']}"
    if is_published(server, read_entry(server)):
        print(f"The MCP Registry already lists {label}.")
        return
    run([publisher, "login", "github-oidc"], check=True)
    run([publisher, "publish", str(server_path)], check=True)
    for _ in range(10):
        if is_published(server, read_entry(server)):
            print(f"Published {label} to the MCP Registry.")
            return
        sleep(15)
    raise TimeoutError(f"The MCP Registry does not list {label} after publishing")


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("version", help="print the version a release tag names")
    command.add_argument("tag")
    command = commands.add_parser("stamp", help="write the release version into a checkout of the tag")
    command.add_argument("root", type=Path)
    command.add_argument("version")
    command = commands.add_parser("packages", help="wait for the NuGet packages and download them")
    command.add_argument("version")
    command.add_argument("output", type=Path)
    command.add_argument("--minutes", type=int, default=90)
    command = commands.add_parser("registry", help="publish server.json to the MCP Registry")
    command.add_argument("server", type=Path)
    command.add_argument("--publisher", required=True)
    args = parser.parse_args()
    if args.command == "version":
        print(release_version(args.tag))
    elif args.command == "stamp":
        print("\n".join(stamp(args.root, args.version)) or "The checkout already has this version.")
    elif args.command == "packages":
        packages(args.version, args.output, args.minutes)
    else:
        registry(args.server, args.publisher)


if __name__ == "__main__":
    sys.exit(main())
