"""Pinned native-reader replay of known local, synthetic archive entries."""
import ctypes
import hashlib
import os
import subprocess

maximum_output = 8 * 1024 * 1024

def digest(data):
    return hashlib.sha256(data).hexdigest()


def summarize(data, expected=None):
    return {"size": len(data), "sha256": digest(data), "exact": None if expected is None else data == expected}


def bind(library, name, returns, *args):
    method = getattr(library, name)
    method.restype = returns
    method.argtypes = args
    return method


def inspect_libarchive(path, raw, expected, skip_names=()):
    library = ctypes.CDLL(path)
    pointer, integer, size, offset, cstring = (
        ctypes.c_void_p, ctypes.c_int, ctypes.c_size_t, ctypes.c_ssize_t, ctypes.c_char_p
    )
    new = bind(library, "archive_read_new", pointer)
    support = bind(library, "archive_read_support_format_rar", integer, pointer)
    open_memory = bind(library, "archive_read_open_memory", integer, pointer, pointer, size)
    next_header = bind(library, "archive_read_next_header", integer, pointer, ctypes.POINTER(pointer))
    pathname = bind(library, "archive_entry_pathname", cstring, pointer)
    read = bind(library, "archive_read_data", offset, pointer, pointer, size)
    skip = bind(library, "archive_read_data_skip", integer, pointer)
    error = bind(library, "archive_error_string", cstring, pointer)
    free = bind(library, "archive_read_free", integer, pointer)
    stream = new()
    if not stream:
        raise MemoryError("Cannot create the native libarchive reader")
    source = ctypes.create_string_buffer(raw)
    buffer = ctypes.create_string_buffer(8192)
    result = {"members": []}
    try:
        result["support"] = support(stream)
        result["open"] = open_memory(stream, source, len(raw))
        if result["open"] != 0:
            result["error"] = (error(stream) or b"").decode("utf-8", "replace")
            return result
        total = 0
        while len(result["members"]) <= len(expected):
            entry = pointer()
            status = next_header(stream, ctypes.byref(entry))
            if status != 0:
                result["terminal"] = status
                result["error"] = (error(stream) or b"").decode("utf-8", "replace")
                return result
            name = pathname(entry).decode("ascii")
            if name in skip_names:
                skipped = skip(stream)
                result["members"].append({"name": name, "skipped": skipped,
                                          "error": (error(stream) or b"").decode("utf-8", "replace")})
                if skipped != 0:
                    return result
                continue
            data = bytearray()
            while True:
                count = read(stream, buffer, len(buffer))
                if count <= 0:
                    break
                total += count
                if total > maximum_output:
                    raise ValueError("Synthetic corpus exceeds the proof output ceiling")
                data.extend(buffer.raw[:count])
            result["members"].append({
                "name": name, "readStatus": count, **summarize(data, expected.get(name)),
                "error": (error(stream) or b"").decode("utf-8", "replace"),
            })
            if count < 0:
                return result
        raise ValueError("Unexpected extra members in synthetic corpus")
    finally:
        result["free"] = free(stream)


def observe(archive, expected, programs, skip_names=()):
    raw = archive.read_bytes()
    if len(raw) > maximum_output or sum(len(data) for data in expected.values()) > maximum_output:
        raise ValueError("Synthetic corpus exceeds the proof size ceiling")
    env = {key: value for key, value in os.environ.items() if key != "RARINISWITCHES"}
    env.update(TZ="UTC", LC_ALL="C.UTF-8")
    shelf = archive.parent
    def run(reader, command):
        return subprocess.run([programs[reader], *command], cwd=shelf, env=env, stdin=subprocess.DEVNULL,
                              capture_output=True, timeout=15, check=False)

    readers = {}
    for reader, test, listed, extract in (
        ("rar723", ("t", "-cfg-", "-idq", "-p-"), ("lb", "-cfg-", "-p-"), ("p", "-cfg-", "-idq", "-p-")),
        ("7-Zip", ("t", "-y", "-bsp0"), ("l", "-slt", "-y", "-bsp0"), ("x", "-so", "-y", "-bsp0")),
    ):
        verdict = run(reader, (*test, archive.name))
        listing = run(reader, (*listed, archive.name))
        lines = listing.stdout.decode("utf-8", "replace").splitlines()
        names = [line.removeprefix("Path = ") for line in lines if line.startswith("Path = ")][1:] if reader == "7-Zip" else lines
        members = []
        for name, reference in expected.items():
            entry = run(reader, (*extract, archive.name, name))
            members.append({"name": name, "exit": entry.returncode, **summarize(entry.stdout, reference),
                            "error": entry.stderr.decode("utf-8", "replace")})
        readers[reader] = {"testExit": verdict.returncode, "listExit": listing.returncode, "list": names,
                           "members": members}
    readers["libarchive"] = inspect_libarchive(programs["libarchive"], raw, expected)
    if skip_names:
        readers["libarchiveSelected"] = inspect_libarchive(programs["libarchive"], raw, expected, skip_names)
    return {"archive": archive.name, **summarize(raw), "readers": readers}


def require_exact(outcome, names):
    for reader in ("rar723", "7-Zip"):
        actual = outcome["readers"][reader]
        if actual["testExit"] != 0 or actual["listExit"] != 0 or actual["list"] != names:
            raise ValueError(f"{reader} did not verify the archive: {actual}")
        if [member["name"] for member in actual["members"]] != names or any(
            member["exit"] != 0 or not member["exact"] for member in actual["members"]
        ):
            raise ValueError(f"{reader} did not extract exact members: {actual}")
    actual = outcome["readers"]["libarchive"]
    if actual["terminal"] != 1 or [member["name"] for member in actual["members"]] != names or any(
        member["readStatus"] != 0 or not member["exact"] for member in actual["members"]
    ):
        raise ValueError(f"libarchive did not extract exact ordered members: {actual}")
