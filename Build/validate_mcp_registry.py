"""Validate OfficeIMO's Registry metadata and NuGet ownership contract."""

import argparse
import json
from pathlib import Path
import subprocess
import tempfile
from xml.etree import ElementTree
from zipfile import ZipFile


SCHEMA_URL = "https://static.modelcontextprotocol.io/schemas/2025-12-11/server.schema.json"
ROOT = Path(__file__).resolve().parent.parent


def validate_metadata(server, schema):
    from jsonschema import Draft7Validator, FormatChecker

    if server.get("$schema") != SCHEMA_URL:
        raise ValueError("Registry metadata must use the pinned official schema")
    Draft7Validator(schema, format_checker=FormatChecker()).validate(server)


def validate_release_versions(server, plugin_version):
    packages = [package for package in server.get("packages", [])
                if package.get("registryType") == "nuget" and package.get("identifier") == "OfficeIMO.Tool"]
    if len(packages) != 1:
        raise ValueError("Registry metadata must declare exactly one OfficeIMO.Tool NuGet package")
    if server.get("version") != plugin_version or packages[0].get("version") != plugin_version:
        raise ValueError("Registry, NuGet package and plugin versions must match")


def validate_subfolder(server, root=ROOT):
    subfolder = server.get("repository", {}).get("subfolder")
    if not subfolder:
        raise ValueError("Registry metadata must name the repository subfolder of the server")
    folder = (root / subfolder).resolve()
    if root.resolve() not in folder.parents or not folder.is_dir():
        raise ValueError(f"Repository subfolder {subfolder} is not a folder in the repository")
    if not (folder / "OfficeIMO.Tool.csproj").is_file() or not (folder / "server.json").is_file():
        raise ValueError(f"Repository subfolder {subfolder} must contain the OfficeIMO.Tool project and server.json")


def validate_marker(readme, server):
    marker = f'<!-- mcp-name: {server["name"]} -->'
    markers = [line.strip() for line in readme.splitlines() if "mcp-name:" in line]
    if markers != [marker]:
        raise ValueError(f"README must contain exactly one ownership marker: {marker}")


def validate_launcher_version(mcp, plugin_version):
    arguments = mcp["mcpServers"]["officeimo"]["args"]
    pins = [argument for argument in arguments if argument.startswith("OfficeIMO.Tool@")]
    if pins != [f"OfficeIMO.Tool@{plugin_version}"]:
        raise ValueError("MCP launcher version must match the plugin")


def validate_package(package, server, expected_version=None):
    with ZipFile(package) as archive:
        nuspecs = [name for name in archive.namelist() if name.endswith(".nuspec")]
        if len(nuspecs) != 1:
            raise ValueError("Expected one NuGet package manifest")
        manifest = ElementTree.fromstring(archive.read(nuspecs[0]))
        metadata = manifest.find("{*}metadata")
        if metadata is None or metadata.findtext("{*}id") != "OfficeIMO.Tool":
            raise ValueError("Expected the OfficeIMO.Tool package")
        if expected_version is not None and metadata.findtext("{*}version") != expected_version:
            raise ValueError("Published NuGet package version must match the plugin")
        readme_path = metadata.findtext("{*}readme")
        if not readme_path:
            raise ValueError("The NuGet package must declare a README")
        validate_marker(archive.read(readme_path).decode("utf-8-sig"), server)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=("metadata", "package"))
    parser.add_argument("package", nargs="?")
    parser.add_argument("--expected-version")
    parser.add_argument("--root", type=Path, default=ROOT, help="checkout whose metadata is validated")
    args = parser.parse_args()
    root = args.root
    server = json.loads((root / "Sources/OfficeIMO.Tool/server.json").read_text())
    if args.mode == "package":
        if not args.package:
            parser.error("package mode requires a .nupkg path")
        validate_package(args.package, server, args.expected_version)
    else:
        if server.get("$schema") != SCHEMA_URL:
            raise ValueError("Registry metadata must use the pinned official schema")
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "schema.json"
            subprocess.run(["pwsh", "-NoProfile", "-File", str(ROOT / "Build/Ci/Save-CheckDownload.ps1"),
                            "-Uri", SCHEMA_URL, "-DestinationPath", str(path)], check=True)
            schema = json.loads(path.read_text(encoding="utf-8"))
        validate_metadata(server, schema)
        validate_subfolder(server, root)
        plugin = json.loads((root / ".agents/plugins/officeimo-document-tools/plugin.json").read_text())
        validate_release_versions(server, plugin["version"])
        mcp = json.loads((root / ".agents/plugins/officeimo-document-tools/mcp.json").read_text())
        validate_launcher_version(mcp, plugin["version"])
        validate_marker((root / "Sources/OfficeIMO.Tool/README.md").read_text(), server)


if __name__ == "__main__":
    main()
