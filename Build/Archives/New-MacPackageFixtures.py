#!/usr/bin/env python3
"""Regenerates the XAR and macOS installer package fixtures with the tools that ship with macOS.

pkgbuild, productbuild and xar write the archives; pkgutil --expand-full and xar -x read them back for manifest.json.
Nothing is installed or signed. The owner, inode and time fields of the XAR tables of contents describe the machine that built
the files, so they are replaced with fixed values and the table's checksum is updated. The payloads stay as they were written.
"""
import hashlib
import json
import os
from pathlib import Path
import re
import struct
import subprocess
import sys
import tempfile
import zlib

EPOCH = 1577930645
NUMBERS = "".join(f"{number}\n" for number in range(4000)).encode()


def run(*arguments):
    subprocess.run([str(argument) for argument in arguments], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def write(path, content, mode=0o644):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(content)
    path.chmod(mode)


def age(root):
    for folder, folders, files in os.walk(root, topdown=False):
        for name in folders + files:
            os.utime(Path(folder, name), (EPOCH, EPOCH), follow_symlinks=False)
    os.utime(root, (EPOCH, EPOCH))


def normalize(path):
    """Replaces what the table of contents says about the build machine."""
    data = path.read_bytes()
    _, header, version, packed, _, algorithm = struct.unpack(">4sHHQQI", data[:28])
    heap = data[header + packed:]
    toc = zlib.decompress(data[header:header + packed]).decode()
    for name, value in (("user", "builder"), ("group", "staff"), ("uid", "501"), ("gid", "20"), ("inode", "1"), ("deviceno", "1")):
        toc = re.sub(rf"<{name}>(?!root<|wheel<|0<)[^<]*</{name}>", f"<{name}>{value}</{name}>", toc)
    toc = re.sub(r"<([amc]time)>[^<]*</", r"<\1>2020-01-02T02:04:05Z</", toc)
    toc = re.sub(r"<creation-time>[^<]*</", "<creation-time>2020-01-02T02:04:05</", toc)
    toc = re.sub(r"\s*<FinderCreateTime>.*?</FinderCreateTime>", "", toc, flags=re.S)
    style, location = re.search(r'<checksum style="(\w+)">(.*?)</checksum>', toc, flags=re.S).groups()
    size, offset = (re.search(rf"<{name}>(\d+)</", location).group(1) for name in ("size", "offset"))
    encoded = toc.encode()
    compressed = zlib.compress(encoded, 9)
    digest = hashlib.new(style, compressed).digest()
    assert len(digest) == int(size)
    heap = heap[:int(offset)] + digest + heap[int(offset) + len(digest):]
    path.write_bytes(struct.pack(">4sHHQQI", b"xar!", 28, version, len(compressed), len(encoded), algorithm) + compressed + heap)


def listing(root):
    members = {}
    for folder, folders, files in os.walk(root):
        for name in sorted(folders + files):
            path = Path(folder, name)
            key = path.relative_to(root).as_posix()
            if path.is_symlink():
                members[key] = {"kind": "SymbolicLink", "target": os.readlink(path)}
            elif path.is_dir():
                members[key] = {"kind": "Directory"}
            else:
                members[key] = {"kind": "File", "mode": format(path.stat().st_mode & 0o7777, "o"),
                                "sha256": hashlib.sha256(path.read_bytes()).hexdigest()}
    return dict(sorted(members.items()))


def main(output):
    output.mkdir(parents=True, exist_ok=True)
    manifest = {}
    with tempfile.TemporaryDirectory() as folder:
        work = Path(folder)
        root = work / "root"
        write(root / "usr/local/bin/tool", b"#!/bin/sh\nexit 0\n", 0o755)
        write(root / "usr/local/share/sample/readme.txt", b"Installer packages hold files.\n")
        write(root / "usr/local/share/sample/numbers.txt", NUMBERS)
        write(root / "usr/local/share/sample/empty", b"")
        os.link(root / "usr/local/share/sample/readme.txt", root / "usr/local/share/sample/second-name.txt")
        os.symlink("numbers.txt", root / "usr/local/share/sample/current")
        run("xattr", "-w", "com.example.note", "extended attribute", root / "usr/local/share/sample/readme.txt")
        age(root)
        scripts = work / "scripts"
        write(scripts / "postinstall", b"#!/bin/sh\nexit 0\n", 0o755)
        common = ("--root", root, "--version", "1.0", "--install-location", "/")
        run("pkgbuild", *common, "--identifier", "com.example.tools", "--scripts", scripts, "--compression", "legacy", work / "tools.pkg")
        run("pkgbuild", *common, "--identifier", "com.example.docs", "--compression", "latest", "--min-os-version", "12.0", work / "docs.pkg")
        run("pkgbuild", *common, "--identifier", "com.example.large", "--large-payload", "--compression", "latest", "--min-os-version", "12.0",
            work / "large.pkg")
        run("productbuild", "--package", work / "docs.pkg", "--package", work / "large.pkg", work / "product.pkg")
        # xar records the two names of readme.txt as a hard link, and the name outside ASCII in base64.
        os.symlink("missing", root / "broken")
        write(root / "zażółć gęślą.txt", "Zażółć\n".encode())
        age(root)
        entries = sorted(path.name for path in root.iterdir())
        for codec, checksum in (("bzip2", "sha256"), ("gzip", "sha1")):
            subprocess.run(["xar", "-cf", str(work / f"tree-{codec}.xar"), "--compression", codec, "--toc-cksum", checksum,
                            "--file-cksum", checksum, *entries], check=True, cwd=root)

        for name in ("tools.pkg", "product.pkg", "tree-bzip2.xar", "tree-gzip.xar"):
            target = output / name
            target.write_bytes((work / name).read_bytes())
            normalize(target)
            expanded = work / ("expanded-" + name)
            if name.endswith(".pkg"):
                run("pkgutil", "--expand-full", target, expanded)
                members = {}
                payloads = sorted(path for path in expanded.rglob("*") if path.name in ("Payload", "LargeSegmentedPayload") and path.is_dir())
                for payload in payloads:
                    component = payload.parent.relative_to(expanded).as_posix()
                    if component != ".":
                        members[component] = {"kind": "Directory"}
                    prefix = "" if component == "." else component + "/"
                    members.update({prefix + key: value for key, value in listing(payload).items()})
            else:
                expanded.mkdir()
                run("xar", "-xf", target, "-C", expanded)
                members = listing(expanded)
            manifest[name] = {"sha256": hashlib.sha256(target.read_bytes()).hexdigest(), "members": members}
    (output / "manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


if __name__ == "__main__":
    default = Path(__file__).resolve().parents[2] / "Sources/OfficeIMO.Archives.Tests/Fixtures/Xar"
    main(Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else default)
