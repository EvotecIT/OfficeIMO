"""Passive Windows Cabinet.dll oracle via the published FDI callback ABI."""
import ctypes as c
from io import BytesIO
from pathlib import Path
import os

I = c.c_ssize_t
P = c.c_void_p
U = c.c_uint
S = c.c_ushort
A = c.c_char_p
D = c.c_int32
F = c.CFUNCTYPE

Allocate = F(P, U)
Free = F(None, P)
Open = F(I, A, c.c_int, c.c_int)
Read = F(U, I, P, U)
Write = F(U, I, P, U)
Close = F(c.c_int, I)
Seek = F(D, I, D, c.c_int)


class Notification(c.Structure):
    _fields_ = [('size', D), ('name', A), ('other', A), ('path', A),
                ('user', P), ('handle', I), ('date', S), ('time', S),
                ('attributes', S), ('set_id', S), ('index', S), ('folder', S),
                ('error', c.c_int)]


Notify = F(I, c.c_int, c.POINTER(Notification))


class Error(c.Structure):
    _fields_ = [('operation', c.c_int), ('type', c.c_int), ('set', c.c_int)]


def replay(artifacts, expected_members):
    dll = c.CDLL(str(Path(os.environ['SystemRoot']) / 'System32' / 'cabinet.dll'))
    crt = c.CDLL('ucrtbase.dll')
    crt.malloc.argtypes = [c.c_size_t]
    crt.malloc.restype = P
    crt.free.argtypes = [P]
    crt.free.restype = None
    dll.FDICreate.argtypes = [Allocate, Free, Open, Read, Write, Close, Seek, c.c_int, c.POINTER(Error)]
    dll.FDICreate.restype = P
    dll.FDICopy.argtypes = [P, A, A, c.c_int, Notify, P, P]
    dll.FDICopy.restype = c.c_int
    dll.FDIDestroy.argtypes = [P]
    dll.FDIDestroy.restype = c.c_int
    prefix = b'C:\\fdi-oracle\\'
    inputs = {prefix + name.encode('ascii'): blob for name, blob in artifacts.items()}
    files = {}
    pending = {}
    outputs = {}
    log = []
    next_handle = 1

    def add(blob):
        nonlocal next_handle
        handle = next_handle
        next_handle += 1
        files[handle] = BytesIO(blob)
        return handle

    @Open
    def open_input(name, flags, mode):
        if name not in inputs:
            log.append(['unavailable', name.decode('ascii', 'backslashreplace')])
            return -1
        return add(inputs[name])

    @Read
    def read(handle, dest, length):
        if handle not in files:
            return -1
        part = files[handle].read(length)
        c.memmove(dest, part, len(part))
        return len(part)

    @Write
    def write(handle, source, length):
        if handle not in pending or files[handle].tell() + length > pending[handle][1]:
            return -1
        return files[handle].write(c.string_at(source, length))

    @Close
    def close(handle):
        del files[handle]
        return 0

    @Seek
    def seek(handle, position, mode):
        try:
            return files[handle].seek(position, mode)
        except (KeyError, ValueError):
            return -1

    @Notify
    def notify(kind, pointer):
        info = pointer.contents
        name = (info.name or b'').decode('ascii', 'backslashreplace')
        if kind == 0:
            log.append(['cabinet', info.index, info.set_id, name])
        elif kind == 1:
            log.append(['partial', name, (info.other or b'').decode('ascii', 'backslashreplace')])
        elif kind == 2:
            if name in outputs:
                return 0
            if name not in expected_members or info.size != len(expected_members[name]):
                log.append(['unexpected_member', name, info.size])
                return -1
            handle = add(b'')
            pending[handle] = name, info.size
            return handle
        elif kind == 3:
            candidate, size = pending.pop(info.handle)
            data = files.pop(info.handle).getvalue()
            if candidate != name or len(data) != size:
                log.append(['incomplete_member', name, len(data), size])
                return 0
            outputs[name] = data
            return 1
        elif kind == 4:
            log.append(['next', name, info.error])
            if info.error or prefix + info.name not in inputs:
                return -1
        return 0

    error = Error()
    allocate = Allocate(crt.malloc)
    free = Free(crt.free)
    handle = dll.FDICreate(allocate, free, open_input, read, write, close, seek, -1, c.byref(error))
    if not handle:
        raise OSError('FDICreate failed', error.operation, error.type)
    try:
        # FDI follows continuation when copying a spanning file. Explicitly open each cabinet
        # as well to enumerate files that start after a completed folder or at a clean seam.
        for name in artifacts:
            if not dll.FDICopy(handle, name.encode('ascii'), prefix, 0, notify, None, None):
                return dict(ok=False, error=[error.operation, error.type, error.set], events=log), outputs
        return dict(ok=True, error=None, events=log), outputs
    finally:
        if not dll.FDIDestroy(handle):
            raise OSError('FDIDestroy failed', error.operation, error.type)


if __name__ == '__main__':
    import sys
    for name in sys.argv[1:]:
        root = Path(name)
        archives = {p.name: p.read_bytes() for p in sorted(root.glob('*.cab'))}
        expected = {p.name: p.read_bytes() for p in sorted(root.glob('*.bin'))}
        result, output = replay(archives, expected)
        print(name, output == expected, result)
