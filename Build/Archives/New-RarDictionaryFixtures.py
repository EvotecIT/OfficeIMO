"""Reproduce the v29 LZ levels and long-distance fixtures in a private directory.

Pass RAR 6.24, RAR 7.30 and an empty output directory. The checked-in files
use the macOS ARM command-line distributions. No reference code is needed.
"""
import os
from pathlib import Path
import random
import subprocess
import sys

legacy, current, work = map(Path, sys.argv[1:])
work.mkdir(parents=True, exist_ok=True)
os.environ["TZ"] = "UTC"


def produce(tool, archive, name, data, *flags):
    source = work / name
    source.write_bytes(data)
    source.chmod(0o644)
    os.utime(source, (946684800, 946684800))
    if (work / archive).exists():
        raise FileExistsError(archive)
    subprocess.run([tool.resolve(), "a", "-cfg-", "-idq", *flags, archive, name], cwd=work, check=True)
    reader = current.resolve().with_name("unrar")
    subprocess.run([reader, "t", "-idq", archive], cwd=work, check=True)
    if subprocess.check_output([reader, "p", "-inul", archive], cwd=work) != data:
        raise ValueError(f"{archive} differs from its original")


for level in range(1, 6):
    produce(legacy, f"level{level}.rar", "data.bin", b"abcXYZ1234567890" * 128,
            "-ma4", "-md64k", "-mc-", f"-m{level}", "-tsm-", "-s-")
block = random.Random(631).randbytes(1024)
produce(legacy, "distance.rar", "distance.bin", block + b"x" * 70000 + block,
        "-ma4", "-md128k", "-mc-", "-m5", "-tsm-", "-s-")
block = random.Random(631).randbytes(4096)
produce(current, "producer-128m.rar", "far.bin", block + bytes(65 * 1024 * 1024 - len(block)) + block,
        "-ma5", "-md128m", "-m3", "-mc-", "-mt1", "-tsm-", "-qo-")
