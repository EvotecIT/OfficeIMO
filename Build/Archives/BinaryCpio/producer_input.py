import os
import pathlib
import sys

root = pathlib.Path(__file__).resolve().parent
origin = root / 'producer-input'
origin.mkdir(exist_ok=True)
os.umask(0o022)
(origin / 'd').mkdir(exist_ok=True)
(origin / 'd' / 'ab').write_bytes(b'A\x00B')
(origin / 'empty').write_bytes(b'')
(origin / 'even').write_bytes(b'EF')
(origin / 'wide').write_bytes(bytes(range(256)) * 256 + b'END')
if not (origin / 'hard').exists():
    os.link(origin / 'd' / 'ab', origin / 'hard')
if not (origin / 'sym').is_symlink():
    os.symlink('d/ab', origin / 'sym')
if not (origin / 'oddlink').is_symlink():
    os.symlink('empty', origin / 'oddlink')
for name in ['d', 'd/ab', 'empty', 'even', 'wide', 'hard', 'sym', 'oddlink']:
    path = origin / name
    os.utime(path, (0x12345678, 0x12345678), follow_symlinks=False)
    if not path.is_symlink():
        path.chmod(0o777)
print(os.stat(origin / 'd' / 'ab').st_ino, os.stat(origin / 'hard').st_ino)
