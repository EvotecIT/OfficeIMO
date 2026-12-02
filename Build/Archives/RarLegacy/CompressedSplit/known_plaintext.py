"""Check packed commands against immutable known plaintext. This replay observer emits no decoded bytes."""

from envelope import require
from wire_witnesses import dense


def widths(index, flat, lanes):
    return 0 if index < flat else 1 + (index - flat) // lanes


def base(index, flat, lanes):
    return sum(1 << widths(slot, flat, lanes) for slot in range(index))


class KnownPlaintextTrace:
    def __init__(self, packed, source):
        self.bits = "".join(f"{byte:08b}" for byte in packed)
        self.position = 0
        self.source = source
        self.available = 0
        self.lengths = [0] * 404
        self.books = None
        self.recent = []
        self.last = None
        self.low = 0
        self.low_runs = 0
        self.events = []
        self.tokens = []

    def read(self, width):
        require(self.position + width <= len(self.bits), "packed field truncated")
        value = int(self.bits[self.position:self.position + width], 2) if width else 0
        self.position += width
        return value

    def symbol(self, book):
        start = self.position
        for width in range(1, min(15, len(self.bits) - start) + 1):
            stop = start + width
            value = book.get(self.bits[start:stop])
            if value is not None:
                self.position = stop
                kind = next((name for name, candidate in zip(("main", "distance", "low", "recent"), self.books or ())
                             if book is candidate), "precode")
                self.tokens.append((start, stop, kind, value))
                return value
        raise ValueError("no main symbol is decodable")

    @staticmethod
    def book(lengths, may_be_empty=False):
        if may_be_empty and not any(lengths):
            return {}
        return {word: symbol for symbol, word in dense(lengths).items()}

    def table(self, first=False):
        padding = -self.position % 8
        alignment = self.read(padding)
        start = self.position
        require(self.read(1) == 0, "PPMd block")
        retained = bool(self.read(1))
        require(not first or not retained, "first block retains old table")
        old = self.lengths if retained else [0] * 404
        precode = []
        while len(precode) < 20:
            length = self.read(4)
            count = self.read(4) if length == 15 else 0
            if count:
                count += 2
                require(len(precode) + count <= 20, "zero run exceeds 20 entries")
                precode.extend([0] * count)
            else:
                precode.append(length)
        used = sum(1 << (15 - length) for length in precode if length)
        require(0 < used <= (1 << 15), "empty or oversubscribed canonical precode")
        alphabet = self.book(precode)
        new = []
        runs = []
        while len(new) < 404:
            code = self.symbol(alphabet)
            if code < 16:
                new.append((old[len(new)] + code) % 16)
                continue
            width, bias = (3, 3) if code % 2 == 0 else (7, 11)
            count = self.read(width) + bias
            require(len(new) + count <= 404, "table run exceeds 404 values")
            require(code >= 18 or len(new) > 0, "repeat run missing prior length")
            value = new[-1] if code < 18 else 0
            runs.append([code, len(new), count, value])
            new.extend([value] * count)
        self.books = tuple(self.book(new[a:b], may_be_empty=a > 0) for a, b in ((0, 299), (299, 359), (359, 376), (376, 404)))
        self.lengths = new
        self.low = 0
        self.low_runs = 0
        self.events.append({"table_bit": start, "body_bit": self.position, "alignment_bits": padding, "alignment_value": alignment,
                            "delta": retained, "output_offset": self.available,
                            "runs": runs, "code_lengths": new})

    def copy(self, distance, length):
        start = self.available
        require(0 < distance <= min(start, 65536), "copy distance beyond history")
        require(start + length <= len(self.source), "copy exceeds member size")
        for i in range(start, start + length):
            require(self.source[i] == self.source[i - distance], f"copy differs at offset {i}")
        self.available += length
        self.last = distance, length

    def trace(self):
        self.table(first=True)
        while True:
            start = self.position
            main, dist, low, rep = self.books
            symbol = self.symbol(main)
            if symbol < 256:
                require(self.available < len(self.source) and self.source[self.available] == symbol,
                                 f"literal mismatch at {self.available}, input bit={start}")
                self.available += 1
                continue
            if symbol == 256:
                if self.read(1):
                    self.table()
                    continue
                next_table = self.read(1)
                padding = -self.position % 8
                require(self.read(padding) == 0 and self.position == len(self.bits), "bad qualified terminal extent")
                require(self.available == len(self.source), "qualified terminal precedes expected size")
                self.events.append({"terminal_bit": start, "next_file_new_table": next_table, "padding_bits": padding, "output_offset": self.available})
                return self.events
            distance_index = None
            low_index = None
            if symbol == 257:
                raise ValueError(f"VM command observed at output {self.available}, input bit {start}")
            if symbol == 258:
                require(self.last is not None, "no last match")
                distance, length = self.last
            elif 259 <= symbol <= 262:
                index = symbol - 259
                require(index < len(self.recent), "uninitialized recent match")
                distance = self.recent.pop(index)
                self.recent.insert(0, distance)
                index = self.symbol(rep)
                length = 2 + base(index, 8, 4) + self.read(widths(index, 8, 4))
            elif 263 <= symbol <= 270:
                index = symbol - 263
                sizes = (2, 2, 3, 4, 5, 6, 6, 6)
                distance = 1 + sum(1 << width for width in sizes[:index]) + self.read(sizes[index])
                length = 2
                self.recent.insert(0, distance)
            else:
                index = symbol - 271
                length = 3 + base(index, 8, 4) + self.read(widths(index, 8, 4))
                distance_index = self.symbol(dist)
                distance = 1 + base(distance_index, 4, 2)
                width = widths(distance_index, 4, 2)
                if width < 4:
                    distance += self.read(width)
                else:
                    distance += self.read(width - 4) << 4
                    if self.low_runs:
                        self.low_runs -= 1
                    else:
                        low_index = self.symbol(low)
                        if low_index == 16:
                            self.low_runs = 15
                        else:
                            self.low = low_index
                    distance += self.low
                length += distance >= 8192
                self.recent.insert(0, distance)
            self.recent = self.recent[:4]
            self.events.append({"main": symbol, "distance": distance, "length": length, "start_bit": start,
                                "end_bit": self.position, "output_offset": self.available, "distance_symbol": distance_index,
                                "low_symbol": low_index, "low": self.low, "low_run_pending": self.low_runs})
            self.copy(distance, length)
