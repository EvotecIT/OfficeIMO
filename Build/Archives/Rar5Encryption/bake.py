"""Produce small encrypted RAR5 fixtures using an unmodified RARLAB binary."""
from pathlib import Path
import hashlib
import os
import subprocess
import sys

ROOT = Path(__file__).absolute().parent
PASSWORD_ASCII = "Archive-fixture-2026"
PASSWORD_UTF8 = "Zażółć-鍵-🙂"
DEFAULT_CASES = (
    ("clear-store", "clear", "c", 0, PASSWORD_ASCII, ("stored.bin", "aligned.bin", "empty.bin")),
    ("data-crc-store", "data", "c", 0, PASSWORD_ASCII, ("stored.bin", "aligned.bin", "empty.bin")),
    ("headers-crc-store", "headers", "c", 0, PASSWORD_ASCII, ("stored.bin", "aligned.bin", "empty.bin")),
    ("data-blake-store", "data", "b", 0, PASSWORD_ASCII, ("stored.bin", "block-edge.bin")),
    ("headers-blake-store", "headers", "b", 0, PASSWORD_ASCII, ("stored.bin", "block-edge.bin")),
    ("clear-compressed", "clear", "c", 3, PASSWORD_ASCII, ("compressed.bin",)),
    ("data-crc-compressed", "data", "c", 3, PASSWORD_ASCII, ("compressed.bin",)),
    ("headers-blake-compressed", "headers", "b", 3, PASSWORD_ASCII, ("compressed.bin",)),
    ("data-utf8-password", "data", "c", 0, PASSWORD_UTF8, ("stored.bin",)),
    ("headers-utf8-password", "headers", "b", 0, PASSWORD_UTF8, ("stored.bin",)),
)
PINNED_RAR = "56c3c4fd46faa7a9f52264d30cb96813e19ec7c4587d9f18424d7e909cf78555"
PINNED_UNRAR = "926d3a00775ed96afccfdef69c3781334b71ccdb733931edf30f4866e4f08410"
ENV = {key: value for key, value in os.environ.items() if key != "RARINISWITCHES"}
ENV.update({"LC_ALL": "C.UTF-8", "TZ": "UTC"})


def sha(data):
    return hashlib.sha256(data).hexdigest()


def verify_tools(root=ROOT):
    for name, digest in (("rar", PINNED_RAR), ("unrar", PINNED_UNRAR)):
        if sha((root / "rar" / name).read_bytes()) != digest:
            raise ValueError(f"{name} binary SHA-256 mismatch")


def run(executable, args, cwd, ok=True, timeout=5):
    result = subprocess.run(
        [str(ROOT / "rar" / executable), *args],
        cwd=cwd,
        check=False,
        env=ENV,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=timeout,
    )
    if ok and result.returncode:
        raise RuntimeError(f"{executable} exited {result.returncode}: {result.stderr!r} {result.stdout!r}")
    return result


def make_fixtures(destination):
    verify_tools()
    destination.mkdir()
    contents = {
        "empty.bin": b"",
        "stored.bin": hashlib.shake_256(b"RAR5 encryption primary stored fixture").digest(37),
        "aligned.bin": hashlib.shake_256(b"RAR5 encryption exact AES block fixture").digest(32),
        "block-edge.bin": hashlib.shake_256(b"RAR5 encryption BLAKE2sp stripe fixture").digest(513),
        "compressed.bin": (b"This synthetic archive text repeats to trigger RAR5 compression.\n" * 437)
            + b"Known end marker.",
    }
    for name, data in contents.items():
        path = destination / name
        path.write_bytes(data)
        path.chmod(0o644)
        os.utime(path, (1700000000, 1700000000))
    for name, protection, checksum, method, password, files in DEFAULT_CASES:
        password_switch = {"clear": [], "data": ["-p" + password], "headers": ["-hp" + password]}[protection]
        run("rar", [
            "a", "-cfg-", "-inul", "-ep", "-ts-", "-qo-", "-s-",
            f"-ht{checksum}", f"-m{method}", "-md128k",
            *password_switch, name + ".rar", *files,
        ], destination)
    return contents


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Supply a new scratch output directory")
    make_fixtures(Path(sys.argv[1]).absolute())
