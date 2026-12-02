"""Replay the separately authored duplicate-distance and sparse-alphabet witnesses."""
from wire_witnesses import canonical, copy, preamble, wrap


INITIAL = b"ABCDEFGHIJKL"
PRECODE = {symbol: 3 for symbol in (0, 1, 3, 4, 5, 15, 18, 19)}


def declaration(main, distance, recent):
    lengths = [0] * 404
    for offset, tree in ((0, main), (299, distance), (376, recent)):
        for symbol, width in tree.items():
            lengths[offset + symbol] = width
    return lengths


def write_table(declared, baseline=None):
    codes = canonical(PRECODE)
    meta = [PRECODE.get(index, 0) for index in range(20)]
    previous = [0] * 404 if baseline is None else baseline
    changes = ((after - before) % 16 for after, before in zip(declared, previous, strict=True))
    return preamble(meta, baseline is not None) + "".join(codes[change] for change in changes)


def duplicate_distances():
    first_tree = {symbol: 4 for symbol in (*INITIAL, 256, 261, 263, 264)}
    second_tree = first_tree.copy()
    second_tree.update({261: 3, 256: 5, 263: 5})
    recent = {0: 1, 1: 1}
    first_lengths = declaration(first_tree, {}, recent)
    second_lengths = declaration(second_tree, {}, recent)
    first_codes = canonical(first_tree)
    second_codes = canonical(second_tree)
    recent_codes = canonical(recent)
    left = write_table(first_lengths) + "".join(first_codes[symbol] for symbol in INITIAL)
    intermediate = bytearray(INITIAL)
    for distance in (5, 3, 6, 3):
        symbol, operand = (263, distance - 1) if distance <= 4 else (264, distance - 5)
        left += first_codes[symbol] + f"{operand:02b}"
        copy(intermediate, distance, 2)
    left += first_codes[256] + "1"
    padding = -len(left) % 8
    if not padding:
        raise ValueError("The transition witness must exercise ignored alignment bits")
    left += "1" * padding
    right = write_table(second_lengths, first_lengths)
    right += second_codes[261] + recent_codes[1] + second_codes[ord("L")] + second_codes[256]
    correct = intermediate.copy()
    competing = intermediate.copy()
    copy(correct, 3, 3)
    copy(competing, 5, 3)
    if correct == competing:
        raise ValueError("The prior-slot witness must distinguish duplicate insertion from deduplication")
    plain = bytes(correct) + b"L"
    for terminal in ("00", "01"):
        yield f"authored-retained-duplicate-terminal-{terminal}", wrap(left + right + terminal, plain), plain


def sparse_alphabets():
    tree = {symbol: 4 for symbol in (*INITIAL, 256, 258, 263, 264)}
    codes = canonical(tree)
    body = "".join(codes[symbol] for symbol in INITIAL) + codes[263] + "10"
    body += codes[258] + codes[ord("L")] + codes[256] + "00"
    output = bytearray(INITIAL)
    copy(output, 3, 2)
    copy(output, 3, 2)
    plain = bytes(output) + b"L"
    tape = write_table(declaration(tree, {}, {})) + body
    yield "authored-all-secondary-empty", wrap(tape, plain), plain

    tree = {symbol: 4 for symbol in (*INITIAL, 256, 263, 264, 271)}
    distance = {2: 1, 3: 1}
    codes = canonical(tree)
    body = "".join(codes[symbol] for symbol in INITIAL) + codes[271] + canonical(distance)[3]
    body += codes[ord("L")] + codes[256] + "01"
    output = bytearray(INITIAL)
    copy(output, 4, 3)
    plain = bytes(output) + b"L"
    tape = write_table(declaration(tree, distance, {})) + body
    yield "authored-empty-low-and-recent", wrap(tape, plain), plain
