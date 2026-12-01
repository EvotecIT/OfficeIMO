#!/usr/bin/env python3
"""Write original TAR fixtures using GNU tar on Linux or Windows inbox tar.exe."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import subprocess
import tempfile


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("producer", choices=["gnu", "windows"])
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    tool = Path(os.environ["SystemRoot"]) / "System32" / "tar.exe" if args.producer == "windows" else "tar"
    print(subprocess.check_output([tool, "--version"], text=True).splitlines()[0])

    with tempfile.TemporaryDirectory() as work:
        root = Path(work)
        directory = root / "docs"
        directory.mkdir(mode=0o755)
        file = directory / "hello.txt"
        file.write_bytes(b"Hello from an independent TAR producer.\n")
        for path, permissions in [(directory, 0o755), (file, 0o644)]:
            path.chmod(permissions)
            os.utime(path, (1704164645, 1704164645))

        if args.producer == "gnu":
            fixed = ["--owner=0", "--group=0", "--numeric-owner", "--sort=name", "--mode=u+rwX,go+rX,go-w"]
            archives = {
                "gnu-ustar.tar": (["--format=ustar", "--mtime=@1704164645", *fixed], "docs/hello.txt"),
                "gnu-pax.tar": (["--format=pax", "--pax-option=exthdr.name=%d/PaxHeaders/%f,delete=atime,delete=ctime",
                                 "--mtime=@1704164645.123", *fixed], "docs/zażółć.txt"),
                "gnu-incremental.tar": (["--format=gnu", "--incremental", "--mtime=@-1", *fixed], "docs"),
            }
            (directory / "zażółć.txt").write_bytes(b"Polish filename.\n")
        else:
            archives = {"windows-tar-ustar.tar": (["--format=ustar", "--uid=0", "--gid=0", "--uname=root", "--gname=root"],
                                                   "docs/hello.txt")}

        for name, (options, entry) in archives.items():
            path = output / name
            command = [tool, *options, "-cf", path, "-C", root, entry]
            subprocess.run(command, check=True)
            print(json.dumps({"file": name, "sha256": hashlib.sha256(path.read_bytes()).hexdigest()}))


if __name__ == "__main__":
    main()
