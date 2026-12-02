"""Classic split, small ZIP64 and passive-prefix ZIP envelope observer."""
from bisect import bisect_right
from collections import Counter
import hashlib
import itertools
from pathlib import Path
import struct
import zlib

EOCD = b"PK\x05\x06"
LOCATOR = b"PK\x06\x07"
ZIP64 = b"PK\x06\x06"
LOCAL = b"PK\x03\x04"
CENTRAL = b"PK\x01\x02"
SPAN = b"PK\x07\x08"


def sha(data):
    return hashlib.sha256(data).hexdigest()


def take(fmt, data, at):
    return struct.unpack_from("<" + fmt, data, at)


def pack(fmt, *data):
    return struct.pack("<" + fmt, *data)


def eocd_candidates(data):
    floor = max(0, len(data) - 22 - 65535)
    pos = data.rfind(EOCD, floor, len(data) - 18)
    while pos >= floor:
        if pos + 22 <= len(data) and pos + 22 + take("H", data, pos + 20)[0] == len(data):
            yield pos
        pos = data.rfind(EOCD, floor, pos)


def expand_zip64(extra, fields):
    source = None
    pos = 0
    while pos < len(extra):
        tag, count = take("HH", extra, pos)
        pos += 4
        field = extra[pos:pos + count]
        assert len(field) == count
        if tag == 1:
            assert source is None
            source = field
        pos += count
    values = []
    pos = 0
    for value, sentinel, width in fields:
        if value == sentinel:
            assert source is not None and len(source) >= pos + width
            value = int.from_bytes(source[pos:pos + width], "little")
            pos += width
        values.append(value)
    return values, source


def observe(paths, mode, examine=True):
    segments = [Path(path).read_bytes() for path in paths]
    raw = b"".join(segments)
    physical = list(itertools.accumulate([0, *(len(part) for part in segments[:-1])]))
    starts = physical if mode == "true" else [0]
    paths = [Path(p) for p in paths]

    def at_disk(pos, bases=starts):
        disk = bisect_right(bases, pos) - 1
        return [disk, pos - bases[disk]]

    def location(begin, end):
        return dict(zip=at_disk(begin), physical_start=at_disk(begin, physical),
                    physical_end_inclusive=at_disk(end - 1, physical), length=end - begin)

    candidates = []
    valid = []
    for pos in eocd_candidates(raw):
        try:
            row = parse_candidate(raw, pos, starts, mode, at_disk, location, examine)
            valid.append(row)
            candidates.append({"position": pos, "valid": True})
        except (ValueError, AssertionError, struct.error, IndexError, UnicodeDecodeError, zlib.error):
            candidates.append({"position": pos, "valid": False})
    return dict(mode=mode, parts=[dict(name=p.name, bytes=len(d), sha256=sha(d), first8=d[:8].hex(), base=b)
                                 for p, d, b in zip(paths, segments, physical)],
                first_split_marker=raw[:4].hex(), eocd_candidates=candidates, archives=valid)


def parse_candidate(raw, pos, starts, mode, at_disk, location, examine):
    disk, cd_disk, here, count, size, offset, comment = take("4H2IH", raw, pos + 4)
    classic = dict(disk=disk, central_disk=cd_disk, entries_here=here, entries=count,
                   directory_size=size, directory_offset=offset, comment=comment,
                   physical=location(pos, pos + 22 + comment))
    assert disk == len(starts) - 1 or disk == 0xFFFF
    central_end = pos
    ext = None
    if raw[pos - 20:pos - 16] == LOCATOR:
        ldisk, loff, ndisks = take("IQI", raw, pos - 16)
        assert ldisk < len(starts) and ndisks == len(starts)
        loc = starts[ldisk] + loff
        assert raw[loc:loc + 4] == ZIP64
        remaining, made, needs, zdisk, cd_disk, zip64_here, count, size, offset = take("Q2H2I4Q", raw, loc + 4)
        assert loc + 12 + remaining == pos - 20 and remaining >= 44 and ldisk == zdisk
        assert at_disk(pos - 20)[0] == at_disk(pos)[0]
        central_end = loc
        ext = dict(locator_disk=ldisk, locator_offset=loff, disks=ndisks, made=made, needs=needs,
                   region=location(loc, pos - 20), locator=location(pos - 20, pos), entries_here=zip64_here,
                   central_disk=cd_disk, entries=count, directory_size=size, directory_offset=offset)

    assert cd_disk < len(starts) and count <= 10000 and size <= central_end
    inferred_start = central_end - size
    declared_start = starts[cd_disk] + offset
    bias = inferred_start - declared_start
    assert bias >= 0 and (mode != "true" or bias == 0)
    where = inferred_start
    members = []
    each_disk = Counter()
    for _ in range(count):
        assert raw[where:where + 4] == CENTRAL
        made, ver, flags, method, _, _, crc, packed, expanded, n, x, c, start_disk, _, _, local = take(
            "6H3I5H2I", raw, where + 4)
        end = where + 46 + n + x + c
        assert end <= central_end
        central = location(where, end)
        assert mode != "true" or central["physical_start"][0] == central["physical_end_inclusive"][0]
        each_disk[central["zip"][0]] += 1
        name = raw[where + 46:where + 46 + n]
        extra = raw[where + 46 + n:where + 46 + n + x]
        ((expanded, packed, local, start_disk), zextra) = expand_zip64(
            extra, [(expanded, 0xFFFFFFFF, 8), (packed, 0xFFFFFFFF, 8),
                    (local, 0xFFFFFFFF, 8), (start_disk, 0xFFFF, 4)])
        assert start_disk < len(starts)
        members.append(dict(name=name.decode("utf-8"), raw_name=name.hex(), crc=f"{crc:08x}",
                            expanded=expanded, packed=packed, central=central, local_disk=start_disk,
                            local_relative=local, flags=flags, method=method, version=ver,
                            central_zip64=None if zextra is None else zextra.hex()))
        where = end
    assert where == central_end
    # Native Info-ZIP underreports the final disk by one when central records span.
    observed_here = each_disk[disk]
    classic["measured_entries_here"] = observed_here
    classic["entries_here_matches"] = here in (0xFFFF, observed_here)
    assert classic["entries_here_matches"] or (mode == "true" and cd_disk < disk and here + 1 == observed_here)
    if ext:
        assert ext["entries_here"] == each_disk[ext["locator_disk"]]

    coords = sorted((starts[row["local_disk"]] + row["local_relative"] + bias, i)
                    for i, row in enumerate(members))
    for j, (loc, i) in enumerate(coords):
        row = members[i]
        assert loc < inferred_start and raw[loc:loc + 4] == LOCAL
        ver, flags, method, _, _, crc, packed, expanded, n, x = take("5H3I2H", raw, loc + 4)
        assert (flags, method) == (row["flags"], row["method"])
        after = loc + 30 + n + x
        assert raw[loc + 30:loc + 30 + n].hex() == row["raw_name"]
        head = location(loc, after)
        assert mode != "true" or head["physical_start"][0] == head["physical_end_inclusive"][0]
        extra = raw[loc + 30 + n:after]
        ((uexp, upack), zextra) = expand_zip64(extra, [(expanded, 0xFFFFFFFF, 8), (packed, 0xFFFFFFFF, 8)])
        packed_end = after + row["packed"]
        bound = coords[j + 1][0] if j + 1 < len(coords) else inferred_start
        assert packed_end <= bound
        descriptor = None
        if flags & 8:
            checksum = int(row["crc"], 16)
            dsize = "IQQ" if zextra is not None else "III"
            encoded = pack(dsize, checksum, row["packed"], row["expanded"])
            suffix = raw[packed_end:bound]
            assert suffix in (encoded, SPAN + encoded)
            descriptor = dict(**location(packed_end, bound), bytes=suffix.hex(), signed=suffix.startswith(SPAN),
                              width=64 if zextra is not None else 32)
        else:
            assert (uexp, upack, f"{crc:08x}") == (row["expanded"], row["packed"], row["crc"])
            assert packed_end == bound
        if examine:
            source = raw[after:packed_end]
            if method == 0:
                data = source
            else:
                assert method == 8
                reader = zlib.decompressobj(wbits=-15)
                data = reader.decompress(source) + reader.flush()
                assert reader.eof and not reader.unused_data and not reader.unconsumed_tail
            assert len(data) == row["expanded"] and f"{zlib.crc32(data):08x}" == row["crc"]
            row["decoded_sha256"] = sha(data)
        row.update(local=head, local_version=ver, local_zip64=None if zextra is None else zextra.hex(),
                   packed_location=None if packed_end == after else location(after, packed_end),
                   descriptor=descriptor)
    payload_start = coords[0][0] if coords else inferred_start
    return dict(eocd=classic, zip64=ext, prefix_bias=bias, first_local_or_directory=payload_start,
                central_counts=dict(each_disk), members=members)
