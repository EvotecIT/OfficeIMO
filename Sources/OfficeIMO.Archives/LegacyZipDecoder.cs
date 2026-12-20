namespace OfficeIMO.Archives;

/// <summary>Read-only ZIP methods 1–6, PKWARE APPNOTE sections 5.1–5.3.
/// The caller bounds the packed stream, reserves expansion and checks the member CRC.</summary>
internal sealed class LegacyZipDecoder(Stream input, Stream output, long size, ArchiveBlockBudget budget, CancellationToken token) {
    private readonly byte[] _buffer = new byte[8192];
    private long _written;
    private uint _bits;
    private int _available;

    internal static long Decode(Stream input, Stream output, long size, int method, int flags, ArchiveBlockBudget budget, CancellationToken token) {
        int workspace = method switch {
            1 => 8192 * 6,
            6 => (flags & 2) != 0 ? 8192 : 4096,
            _ => 256 << (method - 1)
        };
        ArchiveLimits.Check(workspace, budget.MaximumWindow, nameof(ArchiveReaderOptions.MaxWindowBytes));
        var decoder = new LegacyZipDecoder(input, output, size, budget, token);
        if (method == 1) decoder.Shrink();
        else if (method == 6) decoder.Implode(flags);
        else decoder.Reduce(method - 1);
        int tail = (int)(decoder._written & 8191);
        if (tail != 0) output.Write(decoder._buffer, 0, tail);
        return decoder._written;
    }

    private int Read(int count) {
        while (_available < count) {
            int value = input.ReadByte();
            if (value < 0) throw ArchiveCorruption.Create("Truncated legacy ZIP compressed data.");
            _bits |= (uint)value << _available;
            _available += 8;
        }
        int result = (int)(_bits & ((1u << count) - 1));
        _bits >>= count;
        _available -= count;
        return result;
    }

    private void Emit(int value) {
        if (_written >= size) throw ArchiveCorruption.Create("Legacy ZIP data exceeds the declared length.");
        _buffer[(int)(_written++ & 8191)] = (byte)value;
        if ((_written & 8191) == 0) {
            token.ThrowIfCancellationRequested();
            output.Write(_buffer, 0, _buffer.Length);
        }
    }

    private void Copy(int distance, int length) {
        // Both Reduce and Implode define a zero-filled prehistory.
        while (length-- > 0) Emit(_buffer[(int)((_written - distance) & 8191)]);
    }

    private void Shrink() {
        const int capacity = 8192;
        var prefix = new short[capacity];
        var suffix = new byte[capacity];
        var parents = new bool[capacity];
        // Decoded strings are kept last byte first.
        var text = new byte[capacity];
        var last = new byte[capacity];
        int lastLength = 0;
        for (int i = 257; i < capacity; i++) prefix[i] = -1;
        int previous = -1, width = 9, next = 257;
        while (_written < size) {
            int code = Read(width);
            if (code == 256) {
                token.ThrowIfCancellationRequested();
                int action = Read(width);
                if (action == 1 && width < 13) { width++; continue; }
                if (action != 2) throw ArchiveCorruption.Create("Invalid ZIP Shrink control code.");
                budget.Charge(0, capacity * 2);
                Array.Clear(parents, 0, capacity);
                for (int i = 257; i < capacity; i++)
                    if (prefix[i] >= 257) parents[prefix[i]] = true;
                for (int i = 257; i < capacity; i++)
                    if (!parents[i]) prefix[i] = -1;
                next = 257;
                continue;
            }

            while (next < capacity && prefix[next] != -1) next++;
            int current = code, depth = 0;
            while (current >= 257) {
                // The entry this step adds is the previous string plus its own first byte. After a partial clear
                // an earlier entry can extend it too, and the previous code's own entry may already be gone.
                if (current == next && lastLength > 0) {
                    if (depth + lastLength >= capacity) throw ArchiveCorruption.Create("Invalid ZIP Shrink dictionary reference.");
                    text[depth++] = last[lastLength - 1];
                    Array.Copy(last, 0, text, depth, lastLength);
                    depth += lastLength - 1;
                    current = text[depth];
                    break;
                }
                if (depth == capacity - 1 || prefix[current] < 0)
                    throw ArchiveCorruption.Create("Invalid ZIP Shrink dictionary reference.");
                text[depth++] = suffix[current];
                current = prefix[current];
            }
            text[depth++] = (byte)current;
            for (int i = depth; i > 0;) Emit(text[--i]);
            if (previous >= 0 && next < capacity) {
                prefix[next] = (short)previous;
                suffix[next++] = (byte)current;
            }
            (text, last) = (last, text);
            lastLength = depth;
            previous = code;
        }
    }

    private void Reduce(int factor) {
        var followers = new byte[256][];
        for (int i = 255; i >= 0; i--) {
            var set = followers[i] = new byte[Read(6)];
            for (int j = 0; j < set.Length; j++) set[j] = (byte)Read(8);
        }
        int last = 0;
        int Next() {
            byte[] set = followers[last];
            if (set.Length == 0 || Read(1) != 0) return last = Read(8);
            int width = 1;
            while ((1 << width) < set.Length) width++;
            int index = Read(width);
            if (index >= set.Length) throw ArchiveCorruption.Create("Invalid ZIP Reduce follower index.");
            return last = set[index];
        }

        int mask = 255 >> factor;
        while (_written < size) {
            int value = Next();
            if (value != 144) { Emit(value); continue; }
            int control = Next();
            if (control == 0) { Emit(144); continue; }
            int length = control & mask;
            if (length == mask) length += Next();
            Copy(((control >> (8 - factor)) << 8) + Next() + 1, length + 3);
        }
    }

    private void Implode(int flags) {
        int lowBits = (flags & 2) == 0 ? 6 : 7;
        var literals = (flags & 4) == 0 ? null : new Tree(this, 256);
        var lengths = new Tree(this, 64);
        var distances = new Tree(this, 64);
        while (_written < size) {
            if (Read(1) != 0) {
                Emit(literals?.Symbol(this) ?? Read(8));
                continue;
            }
            int distance = Read(lowBits) + (distances.Symbol(this) << lowBits) + 1;
            int length = lengths.Symbol(this);
            if (length == 63) length += Read(8);
            Copy(distance, length + (literals == null ? 2 : 3));
        }
    }

    // APPNOTE assigns codes from longest to shortest, in reverse symbol order.
    // Complementing each incoming bit lets us use ascending canonical ranges.
    private sealed class Tree {
        private readonly int[] _counts = new int[17];
        private readonly int[] _symbols;

        internal Tree(LegacyZipDecoder input, int count) {
            var widths = new int[count];
            int runs = input.Read(8) + 1, used = 0;
            for (int i = 0; i < runs; i++) {
                int width = input.Read(4) + 1;
                int repeat = input.Read(4) + 1;
                if (repeat > count - used) throw ArchiveCorruption.Create("ZIP Implode tree has excess symbols.");
                _counts[width] += repeat;
                while (repeat-- > 0) widths[used++] = width;
            }
            _symbols = new int[count];
            int free = 1, index = 0;
            for (int width = 1; width <= 16; width++) {
                free = free * 2 - _counts[width];
                for (int i = 0; i < count; i++)
                    if (widths[i] == width) _symbols[index++] = i;
            }
            if (used != count || free != 0) throw ArchiveCorruption.Create("Invalid ZIP Implode tree.");
        }

        internal int Symbol(LegacyZipDecoder input) {
            int code = 0, offset = 0;
            for (int i = 1; i <= 16; i++) {
                code = (code << 1) | (1 - input.Read(1));
                if (code < _counts[i]) return _symbols[offset + code];
                code -= _counts[i];
                offset += _counts[i];
            }
            throw ArchiveCorruption.Create("Invalid ZIP Implode code.");
        }
    }
}
