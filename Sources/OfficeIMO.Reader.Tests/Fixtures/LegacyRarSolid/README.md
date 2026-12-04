# Solid legacy RAR Reader fixture

`reader-solid-markdown.rar` contains three synthetic Markdown documents. Its SHA-256 is `8da9cad2a20b50dc7b6df0b863fb561854f72bf9e2dc66489b4ef5b37e0abc2f`.
RARLAB 6.24 produced one version-29 method-`0x33` group with a 64 KiB dictionary. RARLAB 7.23 and 7-Zip 26.06 both tested the archive and extracted each selected document with the exact bytes below. [Solid RAR29 wire evidence](../../../../Build/Archives/RarLegacy/Solid/V29-SOLID-WIRE.md)

| Member | Header flags | Packed bytes | Decoded bytes | Decoded SHA-256 |
| --- | --- | ---: | ---: | --- |
| `A-FIRST.md` | `0x8000` | 489 | 1,755 | `a54d6da4d95ecde9b56c59f1c3bb6d10546866337042f75df49250e05fd1fc1f` |
| `B-NEXT.md` | `0x8010` | 14 | 1,756 | `239a37b07d92e5cefbf807451f1997388f3f38440b6b18b3175d77cd5fd976cf` |
| `C-LAST.md` | `0x8010` | 13 | 1,755 | `b6466cbc0ce272ffc9cf01490689775676b21824adfa935edfa7a6a33f63f95f` |

Grouped decoding produces exactly 5,266 bytes. Three separate reads decode 10,532 bytes in total because each continuation needs its preceding members.

Generate the input in a fresh directory on a Linux filesystem. The RARLAB 6.24 producer binary SHA-256 is `71ab9088d575e438d243672fcc6d36d2f9a39f5a8d4d26e998129cea12dbf682`.

```sh
python3 - <<'PY'
import hashlib
import os
from pathlib import Path

lines = [
    f"Archive sample line {index:02} " + hashlib.sha256(f"reader-solid-{index}".encode("ascii")).hexdigest()[:48]
    for index in range(12)
]
shared = "\n".join(lines) + "\n"
stamp = 1577836800000000000
for name, ordinal in (("A-FIRST.md", "First"), ("B-NEXT.md", "Second"), ("C-LAST.md", "Third")):
    path = Path(name)
    path.write_bytes(f"{ordinal} solid text document.\n{shared}{shared}".encode("ascii"))
    path.chmod(0o644)
    os.utime(path, ns=(stamp, stamp))
PY
LC_ALL=C.UTF-8 TZ=UTC rar a -cfg- -idq -ds -ma4 -m3 -mc- -md64k -s -ts- \
  reader-solid-markdown.rar A-FIRST.md B-NEXT.md C-LAST.md
```
