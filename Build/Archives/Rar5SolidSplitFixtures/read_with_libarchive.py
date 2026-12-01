"""Read an ordered RAR5 volume set through libarchive and print member digests."""

import ctypes
import ctypes.util
import hashlib
import os
import sys


pointer = ctypes.c_void_p
byte_string = ctypes.c_char_p
size = ctypes.c_size_t
library = ctypes.CDLL(os.environ.get("RAR5_EVIDENCE_LIBARCHIVE") or ctypes.util.find_library("archive"))


def bind(name, result, *arguments):
    function = getattr(library, name)
    function.restype = result
    function.argtypes = arguments
    return function


version = bind("archive_version_string", byte_string)
new = bind("archive_read_new", pointer)
configure = bind("archive_read_support_format_rar5", ctypes.c_int, pointer)
open_files = bind("archive_read_open_filenames", ctypes.c_int, pointer, ctypes.POINTER(byte_string), size)
header = bind("archive_read_next_header", ctypes.c_int, pointer, ctypes.POINTER(pointer))
path_name = bind("archive_entry_pathname", byte_string, pointer)
read = bind("archive_read_data", ctypes.c_ssize_t, pointer, pointer, size)
message = bind("archive_error_string", byte_string, pointer)
free = bind("archive_read_free", ctypes.c_int, pointer)


def run(paths):
    source = new()
    files = (byte_string * (len(paths) + 1))(*(os.fsencode(path) for path in paths), None)

    def check(code):
        if code < 0:
            raise RuntimeError(f"{code}: {message(source)!r}")

    try:
        check(configure(source))
        check(open_files(source, files, 4096))
        buffer = ctypes.create_string_buffer(4096)
        entry = pointer()
        while (result := header(source, ctypes.byref(entry))) != 1:
            check(result)
            digest = hashlib.sha256()
            length = 0
            while (count := read(source, buffer, len(buffer))) != 0:
                check(count)
                digest.update(buffer.raw[:count])
                length += count
            print(os.fsdecode(path_name(entry)), length, digest.hexdigest())
    finally:
        free(source)


if __name__ == "__main__":
    print(version().decode())
    run(sys.argv[1:])
