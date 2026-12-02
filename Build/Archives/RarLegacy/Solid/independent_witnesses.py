"""Replay the separately authored three-file solid chain and reset."""
from solid_cases import archive, member
from wire_witnesses import copy, pack


NAMES = ("FIRST.BIN", "SECOND.BIN", "THIRD.BIN", "RESET.BIN")
COMMANDS = (256, 258, 259, 260, 263, 264)


def body(tables, tokens, terminal, fresh=False):
    if len(set(tables)) != 16 or len(tables) != 16:
        raise ValueError("Main alphabet requires 16 distinct width-four symbols")
    codes = {symbol: f"{index:04b}" for index, symbol in enumerate(sorted(tables))}
    stream = "".join(codes[value] + suffix for value, suffix in [*tokens, (256, terminal)])
    if not fresh:
        return pack(stream)

    # Complete width-two precode for lengths 0, 1, 4 and 19. The recent-length
    # tree uses only two slots, independently of the primary witness alphabet.
    precode = ["0010" if value in (0, 1, 4, 19) else "0000" for value in range(20)]
    lengths = ["10" if value in tables else "01" if value in (376, 377) else "00" for value in range(404)]
    return pack("00" + "".join(precode) + "".join(lengths) + stream)


def build():
    initial = b"ABCDEFGHIJ"
    tables = [*initial, *COMMANDS]
    tokens = [(value, "") for value in initial] + [(264, "11"), (ord("B"), "")]
    history = bytearray(initial)
    copy(history, 8, 2)
    history.extend(b"B")
    first = bytes(history)
    packed_first = body(tables, tokens, "00", fresh=True)

    tokens = [(258, ""), (263, "01"), (ord("A"), "")]
    second_start = len(history)
    copy(history, 8, 2)
    copy(history, 2, 2)
    history.extend(b"A")
    second = bytes(history[second_start:])
    packed_second = body(tables, tokens, "00")

    tokens = [(258, ""), (260, "1"), (ord("I"), "")]
    third_start = len(history)
    copy(history, 2, 2)
    source = len(history) - 8
    if not source < second_start < source + 3 or len(second) + 2 >= 8:
        raise ValueError("The third member must require output from both predecessors")
    copy(history, 8, 3)
    history.extend(b"I")
    third = bytes(history[third_start:])

    reset_seed = b"abcdefghij"
    reset_table = [*reset_seed, *COMMANDS]
    reset_tokens = [(value, "") for value in reset_seed] + [(263, "10"), (258, ""), (ord("c"), "")]
    reset = bytearray(reset_seed)
    copy(reset, 3, 2)
    copy(reset, 3, 2)
    reset.extend(b"c")
    packed_reset = body(reset_table, reset_tokens, "00", fresh=True)

    metadata = {
        "thirdOlderMatch": {"distance": 8, "length": 3, "groupSource": source,
                            "secondMemberGroupStart": second_start, "thirdMemberGroupStart": third_start},
        "exactGroupPlaintext": [plain.decode("ascii") for plain in (first, second, third, reset)],
    }

    def cases():
        for selector in ("00", "01"):
            streams = packed_first, packed_second, body(tables, tokens, selector), packed_reset
            yield f"direct-chain-next-reset-{selector}", streams, bytes(reset), False
        streams = packed_first, packed_second, body(tables, tokens, "00"), packed_reset
        yield "bad-first-crc-next-reset", streams, bytes(reset), True

        stale = bytearray(history)
        copy(stale, 8, 3)
        wrong_reset = bytes(stale[len(history):]) + b"c"
        packed_stale = body(reset_table, [(258, ""), (ord("c"), "")], "00", fresh=True)
        streams = packed_first, packed_second, body(tables, tokens, "01"), packed_stale
        yield "clear-reset-rejects-last-match", streams, wrong_reset, False

    def archives():
        for stem, streams, reset_plain, bad_crc in cases():
            contents = dict(zip(NAMES, (first, second, third, reset_plain), strict=True))
            records = [member(name, plain, payload, flags=0x8010 if index in (1, 2) else 0x8000,
                              wrong_crc=bad_crc and index == 0)
                       for index, (name, plain, payload) in enumerate(zip(NAMES, contents.values(), streams, strict=True))]
            yield stem, archive(*records), contents, streams

    return archives(), metadata
