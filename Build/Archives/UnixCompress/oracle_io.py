import ctypes as C
import errno


class RawArchive:
    """Black-box consumer using the libarchive C reader."""
    def __init__(self, path):
        so = self.so = C.CDLL(str(path))
        P, I, S = C.c_void_p, C.c_int, C.c_size_t
        functions = {
            "version_string": (C.c_char_p, ()), "read_new": (P, ()),
            "read_support_filter_compress": (I, (P,)),
            "read_support_format_raw": (I, (P,)),
            "read_support_format_empty": (I, (P,)),
            "read_open_memory": (I, (P, P, S)),
            "read_next_header": (I, (P, C.POINTER(P))),
            "read_data": (C.c_ssize_t, (P, P, S)),
            "filter_code": (I, (P, I)), "errno": (I, (P,)), "error_string": (C.c_char_p, (P,)),
            "read_free": (I, (P,)),
        }
        for name, (restype, argtypes) in functions.items():
            f = getattr(so, "archive_" + name)
            f.restype, f.argtypes = restype, argtypes

    def read(self, buf):
        so = self.so
        arc = so.archive_read_new()
        if not arc:
            raise RuntimeError("archive_read_new failed")
        out = bytearray()
        try:
            for fn in (so.archive_read_support_filter_compress, so.archive_read_support_format_raw,
                       so.archive_read_support_format_empty):
                if fn(arc) != 0:
                    raise RuntimeError("libarchive reader configuration failed")
            src = C.create_string_buffer(buf)
            next_entry = C.c_void_p()
            status = so.archive_read_open_memory(arc, src, len(buf))
            selected = so.archive_filter_code(arc, 0) if status == 0 else None
            if status == 0 and selected != 3:
                return -100, b"", f"compress filter recognition missing ({selected})"
            if status == 0:
                status = so.archive_read_next_header(arc, C.byref(next_entry))
                if status == 1:  # Archive EOF, selected filter produced no bytes.
                    return 0, b"", ""
            if status == 0:
                chunk = C.create_string_buffer(8192)
                while True:
                    count = so.archive_read_data(arc, chunk, len(chunk))
                    if count <= 0:
                        status = count
                        break
                    out.extend(chunk.raw[:count])
                    if len(out) > 4 * 1024**2:
                        raise RuntimeError("libarchive output exceeds replay bound")
            if status < 0 and so.archive_errno(arc) == errno.ENOMEM:
                raise MemoryError("libarchive could not allocate a reader buffer")
            error = so.archive_error_string(arc)
            return status, bytes(out), error.decode(errors="replace") if error else ""
        finally:
            so.archive_read_free(arc)
