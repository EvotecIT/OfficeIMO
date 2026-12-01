"""Produce RAR5 archive sets and qualify their documented outer records."""

from binascii import crc32
import hashlib
import json
import os
from pathlib import Path
import struct
import subprocess
import tempfile

from wire_fixture_format import SIGNATURE, read_block_envelopes, read_vint, sha


def b2sp(data):
    leaves = [hashlib.blake2s(b"".join(data[start:start + 64] for start in range(lane * 64, len(data), 512)),
                              fanout=8, depth=2, node_offset=lane, node_depth=0, inner_size=32,
                              last_node=(lane == 7)).digest() for lane in range(8)]
    return hashlib.blake2s(b"".join(leaves), fanout=8, depth=2, node_offset=0, node_depth=1, inner_size=32,
                           last_node=True).digest()


def read_records(data):
    if not data.startswith(SIGNATURE):
        raise ValueError("RAR5 signature missing")
    offset = len(SIGNATURE)
    while offset < len(data):
        size, begin = read_vint(data, offset + 4)
        boundary = begin + size
        expected_crc = struct.unpack_from("<I", data, offset)[0]
        if crc32(data[offset + 4:boundary]) != expected_crc:
            raise ValueError("header check failed")
        kind, field = read_vint(data, begin)
        flags, field = read_vint(data, field)
        extra_size, field = read_vint(data, field) if flags & 1 else (0, field)
        size_packed, field = read_vint(data, field) if flags & 2 else (0, field)
        packed = data[boundary:boundary + size_packed]
        if len(packed) != size_packed:
            raise ValueError("packed data truncated")
        row = {"offset": offset, "header_end": boundary, "type": kind, "flags": flags, "data_size": size_packed}
        if kind == 1:
            archive_flags, field = read_vint(data, field)
            row["archive_flags"] = archive_flags
            row["number"] = read_vint(data, field)[0] if archive_flags & 2 else None
        elif kind == 5:
            row["end_flags"], field = read_vint(data, field)
        elif kind == 2:
            file_flags, field = read_vint(data, field)
            size_unpacked, field = read_vint(data, field)
            attributes, field = read_vint(data, field)
            mtime = struct.unpack_from("<I", data, field)[0] if file_flags & 2 else None
            if mtime is not None:
                field += 4
            data_crc = struct.unpack_from("<I", data, field)[0] if file_flags & 4 else None
            if data_crc is not None:
                field += 4
            info, field = read_vint(data, field)
            host, field = read_vint(data, field)
            length, field = read_vint(data, field)
            name = data[field:field + length].decode("utf-8")
            extra = {}
            entry = boundary - extra_size
            while entry < boundary:
                extra_length, content = read_vint(data, entry)
                extra_type, contents = read_vint(data, content)
                entry = content + extra_length
                extra[str(extra_type)] = data[contents:entry].hex()
            row.update({
                "name": name, "file_flags": file_flags, "unpacked_size": size_unpacked, "attributes": attributes,
                "mtime": mtime, "data_crc32": None if data_crc is None else f"{data_crc:08x}",
                "compression_info": info, "method": (info >> 7) & 7, "version": info & 63,
                "solid": bool(info & 64), "dictionary": 131072 << ((info >> 10) & 31),
                "host": host, "extras": extra, "packed_sha256": sha(packed),
            })
        yield row, packed
        offset = boundary + size_packed
        if kind == 5:
            break


def frame_boundaries(data):
    frames = []
    for frame in read_block_envelopes(data):
        offset = frame["header_offset_in_member"]
        body = offset + len(frame["header_hex"]) // 2
        bits = frame["payload_bits"]
        frames.append({"offset": offset, "body": body, "end": body + (bits + 7) // 8,
                       "bits": bits, "last": frame["last"], "fresh": frame["fresh_tables"]})
    return frames


def noise(tag, length):
    seed = tag.encode("ascii")
    return b"".join(hashlib.sha256(seed + value.to_bytes(4, "little")).digest()
                    for value in range((length + 31) // 32))[:length]


def suite():
    shared = noise("common", 4200)
    for method in range(1, 6):
        files = {
            "a.bin": shared + shared[:600] * 4,
            "b.bin": shared + noise("other", 2112) + shared[:250],
            "c.bin": shared[410:] + b"x" * 1400,
        }
        yield f"solid-m{method}", ["-s", f"-m{method}"], files
    reset = {name: shared[(-index if index else 0):] + (shared[:550] * 3)
             for index, name in enumerate(("a.bin", "b.bin", "c.bin", "d.bin"))}
    yield "reset-after-two", ["-s2", "-m3"], reset
    mixed = {
        "a.bin": shared + shared[:512] * 3, "b.skip": noise("stored", 310),
        "c.empty": b"", "d.bin": shared + shared[:455] * 3, "e.bin": shared * 2,
    }
    yield "solid-interleaved", ["-s", "-m3", "-msskip"], mixed
    single = {"a.bin": shared + shared[:800] * 5}
    yield "split-crc", ["-s-", "-m3", "-v1200b", "-htc"], single
    yield "split-blake", ["-s-", "-m3", "-v1200b", "-htb"], single
    yield "solid-split-crc", ["-s", "-m3", "-v1200b", "-htc"], {
        "a.bin": shared + shared[:600] * 3,
        "b.bin": shared + noise("new", 4300) + shared[:1500],
        "c.bin": shared[:850] + noise("new", 4300)[:1200],
    }


def run(*args, cwd=None):
    call = subprocess.run([str(value) for value in args], cwd=cwd, stdin=subprocess.DEVNULL, capture_output=True, timeout=40)
    return call.returncode, call.stdout, call.stderr


def probe(rar, archive, members, bsdtar=None, seven_zip=None):
    rar_test = run(rar, "t", "-cfg-", "-p-", archive)[0]
    assert rar_test == 0, (archive, rar_test)
    zip_test = run(seven_zip, "t", "-bsp0", archive)[0] if seven_zip else None
    outcome = {"rar_test": rar_test, "seven_zip_test": zip_test, "members": {}}
    for name, expected in members.items():
        rc, data, err = run(rar, "p", "-cfg-", "-p-", "-inul", archive, name)
        row = {"expected_size": len(expected), "expected_sha256": sha(expected),
               "RAR": {"exit": rc, "sha256": sha(data), "size": len(data), "exact": data == expected}}
        assert rc == 0 and data == expected, (archive, name, rc, row)
        if bsdtar:
            bsd_path = (subprocess.check_output(["wslpath", "-w", str(archive)], text=True).strip()
                        if bsdtar.suffix == ".exe" and os.name != "nt" else archive)
            rc, data, err = run(bsdtar, "-xOf", bsd_path, name)
            row["bsdtar"] = {"exit": rc, "sha256": sha(data), "size": len(data), "exact": data == expected,
                             "error": err.decode(errors="replace").strip()}
        if seven_zip:
            rc, data, err = run(seven_zip, "x", "-so", "-bsp0", archive, name)
            row["7-Zip"] = {"exit": rc, "sha256": sha(data), "size": len(data), "exact": data == expected,
                            "error": err.decode(errors="replace").strip()}
        outcome["members"][name] = row
    return outcome


def qualify_set(volumes, expected):
    by_name = {}
    archived = []
    for path in volumes:
        data = path.read_bytes()
        rows = list(read_records(data))
        archive = {"file": path.name, "size": len(data), "sha256": sha(data), "records": [row for row, _ in rows]}
        archived.append(archive)
        for row, packed in rows:
            if row["type"] != 2:
                continue
            assert not row["file_flags"] & 8 and row["unpacked_size"] == len(expected[row["name"]])
            assert row["version"] == 0 and row["method"] <= 5 and "1" not in row["extras"]
            domain = packed if row["flags"] & 16 else expected[row["name"]]
            row["integrity_domain"] = "packed_part" if row["flags"] & 16 else "whole_unpacked"
            if row["data_crc32"] is not None:
                assert row["data_crc32"] == f"{crc32(domain):08x}"
            if "2" in row["extras"]:
                assert row["extras"]["2"] == (b"\x00" + b2sp(domain)).hex()
            by_name.setdefault(row["name"], []).append((row, packed))
    logical = {}
    for name, parts in by_name.items():
        data = b"".join(packed for _, packed in parts)
        cuts = []
        position = 0
        for row, packed in parts[:-1]:
            position += len(packed)
            cuts.append(position)
        logical[name] = {"cuts": cuts, "packed_sha256": sha(data),
                         "frames": frame_boundaries(data) if parts[0][0]["method"] else []}
    return archived, logical


def generate_producer(out, rar, bsdtar, seven_zip=None):
    """Generate native archive sets and measure the supplied reader binaries."""
    out.mkdir()
    tools = (("rar", rar), ("bsdtar", bsdtar), ("7-Zip", seven_zip))
    output = {"tools": {name: {"sha256": sha(path.read_bytes())} for name, path in tools if path},
              "sets": []}
    for name, switches, expected in suite():
        stage = out / name
        stage.mkdir()
        args = ["a", "-cfg-", "-ma5", "-md128k", "-qo-", "-idq", "-tsm-", "-ds", *switches]
        with tempfile.TemporaryDirectory(dir=out) as directory:
            inputs = Path(directory)
            for filename, data in expected.items():
                target = inputs / filename
                target.write_bytes(data)
                # RAR records the mode of these synthetic inputs in its file headers.
                target.chmod(0o777)
                os.utime(target, (946684800, 946684800))
            rc, stdout, stderr = run(rar, *args, f"{name}.rar", *expected, cwd=inputs)
            assert rc == 0, (name, rc, stdout, stderr)
            volumes = []
            for item in sorted(inputs.glob("*.rar")):
                target = stage / item.name
                target.write_bytes(item.read_bytes())
                volumes.append(target)
        records, logical = qualify_set(volumes, expected)
        oracles = probe(rar, volumes[0], expected, bsdtar, seven_zip)
        output["sets"].append({"name": name, "arguments": args, "volumes": records, "logical": logical,
                               "oracles": oracles})
        print(f"{out.name}/{name}: {len(volumes)} archive file(s)", flush=True)
    (out / "manifest.json").write_text(json.dumps(output, indent=2) + "\n", encoding="utf-8")
