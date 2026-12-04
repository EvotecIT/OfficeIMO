#!/usr/bin/env python3
"""Generate the original PDF inputs for the RAR5 document bundle fixture."""
from pathlib import Path
import os

directory = Path(__file__).parent
page = b"BT /F1 14 Tf 40 170 Td (A verified RAR5 document) Tj ET\n"
objects = [
    b"<< /Type /Catalog /Pages 2 0 R >>",
    b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    f"<< /Length {len(page)} >>\nstream\n".encode("ascii") + page + b"endstream",
    b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
]
data = bytearray(b"%PDF-1.4\n")
offsets = [0]
for ordinal, body in enumerate(objects, 1):
    offsets.append(len(data))
    data.extend(f"{ordinal} 0 obj\n".encode("ascii") + body + b"\nendobj\n")
xref = len(data)
data.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode("ascii"))
for offset in offsets[1:]:
    data.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
data.extend(f"trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode("ascii"))
for name in ["original.pdf", "duplicate.pdf"]:
    path = directory / name
    path.write_bytes(data)
    path.chmod(0o644)
    os.utime(path, (1704164645, 1704164645))
