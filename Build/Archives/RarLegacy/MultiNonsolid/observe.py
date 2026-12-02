"""Use pinned binary producer and independent readers on deterministic RAR fixtures."""
import ctypes
import hashlib
import json
import os
from pathlib import Path
import subprocess


ROOT = Path(__file__).resolve().parent
PIN_FILE = ROOT.parent / "GeneralLz" / "evidence.json"
LIMIT = 2 ** 18


def describe(data):
    return {"size": len(data), "sha256": hashlib.sha256(data).hexdigest()}


def pinned_tools(args):
    pins = json.loads(PIN_FILE.read_text(encoding="utf-8"))["tools"]
    tools = {}
    for label, path in (("rar624", args.rar624), ("rar723", args.rar723),
                        ("sevenZip", args.seven_zip), ("libarchive", args.libarchive)):
        file = path.resolve(strict=True)
        if describe(file.read_bytes())["sha256"] != pins[label]["sha256"]:
            raise ValueError(f"Exact oracle pin differs: {label}")
        tools[label] = file
    return tools


def run(tool, options, work):
    env = dict(os.environ, TZ="UTC", LC_ALL="C.UTF-8")
    env.pop("RARINISWITCHES", None)
    result = subprocess.run([tool, *options], cwd=work, env=env, stdin=subprocess.DEVNULL,
                            capture_output=True, timeout=30, check=False)
    if len(result.stdout) > LIMIT:
        raise ValueError("Unexpectedly large oracle output")
    return result


def normal_name(name):
    return name.rstrip("/\\").replace("\\", "/")


def command_observations(tools, path, members):
    name = path.name
    operations = {
        "rar723": (["lb", "-cfg-", "-p-", name], ["t", "-cfg-", "-idq", "-p-", name],
                   ["p", "-cfg-", "-idq", "-p-", name]),
        "sevenZip": (["l", "-slt", "-ba", name], ["t", "-y", "-bsp0", name],
                     ["x", "-so", "-y", "-bsp0", name]),
    }
    results = {}
    for label, (list_args, check, extract) in operations.items():
        listed = run(tools[label], list_args, path.parent)
        lines = listed.stdout.decode("utf-8").splitlines()
        if label == "sevenZip":
            lines = [line.removeprefix("Path = ") for line in lines if line.startswith("Path = ")]
        result = {"listExit": listed.returncode, "names": [normal_name(line) for line in lines if line],
                  "testExit": run(tools[label], check, path.parent).returncode, "selected": {}}
        for member, plain in members.items():
            output = run(tools[label], [*extract, member], path.parent)
            result["selected"][member] = {"exit": output.returncode, "exact": output.stdout == plain,
                                           **describe(output.stdout)}
        results[label] = result
    return results


class LibArchive:
    def __init__(self, path):
        self.library = ctypes.CDLL(str(path))
        ptr = ctypes.c_void_p
        integer = ctypes.c_int
        size = ctypes.c_size_t
        self.new = self.bind("archive_read_new", ptr)
        self.enable_rar = self.bind("archive_read_support_format_rar", integer, ptr)
        self.open = self.bind("archive_read_open_memory", integer, ptr, ptr, size)
        self.header = self.bind("archive_read_next_header", integer, ptr, ctypes.POINTER(ptr))
        self.name = self.bind("archive_entry_pathname", ctypes.c_char_p, ptr)
        self.read = self.bind("archive_read_data", ctypes.c_ssize_t, ptr, ptr, size)
        self.skip = self.bind("archive_read_data_skip", integer, ptr)
        self.free = self.bind("archive_read_free", integer, ptr)

    def bind(self, name, returns, *arguments):
        call = getattr(self.library, name)
        call.restype = returns
        call.argtypes = arguments
        return call

    def walk(self, archive, wanted=None, reference=None):
        handle = self.new()
        if not handle:
            raise RuntimeError("Cannot create libarchive reader")
        observed = {"names": [], "selected": None}
        try:
            file_bytes = ctypes.create_string_buffer(archive)
            if self.enable_rar(handle) or self.open(handle, file_bytes, len(archive)):
                raise RuntimeError("Cannot open the fixture using libarchive")
            entry = ctypes.c_void_p()
            for _ in range(32):
                status = self.header(handle, ctypes.byref(entry))
                if status:
                    observed["archiveEnd"] = status
                    return observed
                member = normal_name(self.name(entry).decode("ascii"))
                observed["names"].append(member)
                if member == wanted:
                    observed["selected"] = self.read_member(handle, reference)
                    return observed
                status = self.skip(handle)
                if status:
                    observed["archiveEnd"] = status
                    return observed
            raise ValueError("Unexpected native member count")
        finally:
            self.free(handle)

    def read_member(self, handle, reference):
        output = bytearray()
        buffer = ctypes.create_string_buffer(4096)
        while True:
            count = self.read(handle, buffer, len(buffer))
            if count <= 0:
                return {"readEnd": count, "exact": output == reference, **describe(output)}
            output += buffer.raw[:count]
            if len(output) > LIMIT:
                raise ValueError("Unexpectedly large libarchive output")

    def observe(self, path, members):
        blob = path.read_bytes()
        result = self.walk(blob)
        result["selected"] = {name: self.walk(blob, name, plain)["selected"] for name, plain in members.items()}
        return result
