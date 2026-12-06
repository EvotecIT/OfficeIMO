"""Bundle the exact native Windows x64 ODBC driver that the smoke test will open."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile


REPOSITORY = Path(__file__).resolve().parents[2]


def sha256(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def dependency_notices(assets):
    packages, notices = [], {}
    for package, record in sorted(assets["libraries"].items()):
        if record["type"] != "package":
            continue
        folder = next((Path(root) / record["path"] for root in assets["packageFolders"]
                       if (Path(root) / record["path"]).is_dir()), None)
        if folder is None:
            raise FileNotFoundError(f"NuGet package {package} is absent from the restore folders.")
        name, version = package.split("/")
        nuspec = ET.parse(folder / f"{name.lower()}.nuspec")
        packages.append({
            "id": name, "version": version,
            "license": nuspec.findtext(".//{*}license"),
            "copyright": nuspec.findtext(".//{*}copyright"),
        })
        for item in record["files"]:
            path = Path(item)
            if path.parent == Path(".") and re.match(r"^(LICENSE|NOTICE|THIRD[-_ ]?PARTY[-_ ]?NOTICES)([._-]|$)", path.name, re.I):
                notices[f"licenses/{name}-{version}-{path.name}"] = folder / path
    return packages, notices


def bundle(args):
    with args.assets.open(encoding="utf-8-sig") as source:
        assets = json.load(source)
    if "net10.0/win-x64" not in assets["targets"]:
        raise ValueError("The assets must come from the Windows x64 native publish.")
    version = assets["project"]["version"]
    if re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", version) is None:
        raise ValueError(f"Expected a three-part ODBC driver version, got {version}.")
    if re.fullmatch(r"[a-f0-9]{40}", args.source_revision) is None:
        raise ValueError("The source revision must be the full Git commit SHA.")
    binaries = {name: args.publish / name for name in ("OfficeIMO.Odbc.dll", "e_sqlite3.dll")}
    packages, notices = dependency_notices(assets)
    files = {
        **binaries, **notices,
        "README.md": REPOSITORY / "Sources/OfficeIMO.Odbc/README.md",
        "LICENSE": REPOSITORY / "LICENSE",
        "licenses/THIRD-PARTY-NOTICES.md": REPOSITORY / "Sources/OfficeIMO.Odbc/THIRD-PARTY-NOTICES.md",
        # The repository already carries the complete, unmodified Apache-2.0 license text.
        "licenses/Apache-2.0.txt": REPOSITORY / "Sources/OfficeIMO.Adf/Schema/LICENSE-APACHE-2.0.txt",
    }
    manifest = {
        "version": version,
        "runtimeIdentifier": "win-x64",
        "sourceRevision": args.source_revision,
        "workingTreeChanges": args.dirty,
        "files": {name: sha256(path) for name, path in files.items()},
        "nugetPackages": packages,
    }
    args.output.mkdir(parents=True, exist_ok=True)
    package = args.output / f"OfficeIMO.Odbc-{version}-win-x64-{args.source_revision[:12]}.zip"
    with zipfile.ZipFile(package, "x", zipfile.ZIP_DEFLATED) as archive:
        for name, path in files.items():
            archive.write(path, name)
        archive.writestr("manifest.json", json.dumps(manifest, indent=2) + "\n")
    package.with_suffix(".zip.sha256").write_text(f"{sha256(package)}  {package.name}\n", encoding="ascii")
    print(package)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--publish", type=Path, required=True)
    parser.add_argument("--assets", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--source-revision", required=True)
    parser.add_argument("--dirty", action="store_true", help="Mark a local candidate built from working-tree changes.")
    bundle(parser.parse_args())
