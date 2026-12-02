from collections import Counter
import hashlib


def noise(length, tag):
    return b"".join(hashlib.sha256(tag + i.to_bytes(4,"little")).digest()
                    for i in range((length + 31)//32))[:length]


def trace(data, grow9=False):
    """Observe code widths and boundaries without reconstructing the dictionary."""
    block = bool(data[2] & 128)
    maximum = data[2] & 31
    limit = 1 << maximum
    first = 257 if block else 256
    position = 24
    run_start = position
    codes = 0
    width = 9
    next_code = first
    previous = False
    seeded = False
    end = len(data) * 8
    counts, events = Counter(), []
    def align():
        relative = position - run_start
        span = width * 8
        target = run_start + ((relative + span - 1) // span) * span
        return target
    while position + width <= end:
        if next_code == (1 << width) and (width < maximum or (grow9 and width == maximum == 9)):
            new_position = align()
            if new_position == end:
                # The full old-width group can end at EOF without a wider code.
                position = new_position
                break
            if new_position + width + 1 > end:
                raise ValueError(f"incomplete width-growth padding or code at bit {position}")
            events.append(["grow", width, position, new_position, codes])
            position = run_start = new_position
            width += 1
        offset, bit = divmod(position,8)
        code = (int.from_bytes(data[offset:offset+3], "little") >> bit) & ((1 << width) - 1)
        position += width
        codes += 1
        counts[width] += 1
        if block and code == 256:
            if not seeded:
                raise ValueError(f"unseeded clear at bit {position}")
            new_position = align()
            if new_position > end:
                raise ValueError(f"incomplete CLEAR padding at bit {position}")
            events.append(["clear", width, position, new_position, codes])
            position = run_start = new_position
            width, next_code, previous = 9, first, False
        else:
            if not previous and code >= 256 or code > next_code or code == next_code and next_code >= limit:
                raise ValueError(f"invalid code {code} at {position-width}, width {width}, next {next_code}")
            if previous and next_code < limit:
                next_code += 1
            seeded = previous = True
    return {"codes_by_width": dict(sorted(counts.items())), "events":events,
            "tail_bits":end-position}
