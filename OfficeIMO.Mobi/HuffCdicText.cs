using static OfficeIMO.Mobi.PalmDatabase;

namespace OfficeIMO.Mobi;

/// <summary>Decodes the per-book Huffman code table and recursively encoded CDIC phrases.</summary>
internal sealed class HuffCdicText {
    private const int MaximumPhrases = 1 << 20;
    private const int MaximumPhraseDepth = 32;
    private const int MaximumInputPhraseBytes = (int)MobiReader.MaximumInputBytes;
    private readonly uint[] _prefixes = new uint[256];
    private readonly (uint Lowest, uint Highest)[] _bounds = new (uint, uint)[33];
    private readonly List<Phrase> _phrases = new();
    private readonly CancellationToken _token;
    private int _cachedBytes;

    private sealed class Phrase(byte[] bytes, bool literal) {
        internal byte[] Bytes = bytes;
        internal bool Literal = literal;
        internal bool Expanding;
    }

    internal HuffCdicText(PalmDatabase database, MobiHeader header, CancellationToken token) {
        _token = token;
        int offset = header.HuffIndex;
        int count = header.HuffCount;
        int available = database.Count - header.Record;
        if (offset <= header.TextRecords || offset >= available || count < 2 || count > available - offset)
            throw InvalidTable("record range");
        int first = header.Record + offset;
        ReadCodeTable(database.Record(first));

        int total = 0, indexBits = 0, storedBytes = 0;
        for (int i = 1; i < count; i++) {
            token.ThrowIfCancellationRequested();
            ReadOnlySpan<byte> table = database.Record(first + i);
            if (!HasSignature(table, "CDIC") || table.Length < 16 || U32(table, 4) != 16)
                throw InvalidTable("CDIC header");
            int declaredTotal = Number(table, 8), declaredBits = Number(table, 12);
            if (i == 1) {
                total = declaredTotal;
                indexBits = declaredBits;
            }
            if (declaredTotal != total || declaredBits != indexBits || total is < 1 or > MaximumPhrases ||
                indexBits is < 1 or > 16 || _phrases.Count == total)
                throw InvalidTable("CDIC count or index width");

            int entries = Math.Min(1 << indexBits, total - _phrases.Count);
            ReadOnlySpan<byte> payload = table.Slice(16);
            var locations = Slice(payload, 0, entries * 2);
            for (int j = 0; j < entries; j++) {
                token.ThrowIfCancellationRequested();
                int start = U16(locations, j * 2);
                if (start < locations.Length || start > payload.Length - 2) throw InvalidTable("CDIC phrase offset");
                int lengthAndFlags = U16(payload, start);
                // Keep one bounded copy of the input (overlapping offsets in malformed data must not amplify it).
                int length = lengthAndFlags & 0x7fff;
                if (length == 0 || length > MaximumInputPhraseBytes - storedBytes)
                    throw InvalidTable("CDIC phrase size");
                storedBytes += length;
                _phrases.Add(new Phrase(Slice(payload, start + 2, length).ToArray(), (lengthAndFlags & 0x8000) != 0));
            }
        }
        if (_phrases.Count != total) throw InvalidTable("incomplete CDIC dictionary");
    }

    private void ReadCodeTable(ReadOnlySpan<byte> table) {
        if (!HasSignature(table, "HUFF") || table.Length < 24 || U32(table, 4) != 24)
            throw InvalidTable("HUFF header");
        int prefixOffset = Number(table, 8), boundsOffset = Number(table, 12);
        if (prefixOffset < 24 || boundsOffset < 24) throw InvalidTable("HUFF table offset");
        ReadOnlySpan<byte> prefixes = Slice(table, prefixOffset, 256 * 4);
        ReadOnlySpan<byte> ranges = Slice(table, boundsOffset, 32 * 8);
        for (int i = 0; i < _prefixes.Length; i++) {
            uint entry = U32(prefixes, i * 4);
            if ((entry & 31) == 0) throw InvalidTable("zero-length HUFF code");
            _prefixes[i] = entry;
        }
        for (int i = 1; i <= 32; i++)
            _bounds[i] = (U32(ranges, (i - 1) * 8), U32(ranges, (i - 1) * 8 + 4));
    }

    internal int Expand(ReadOnlySpan<byte> record, Span<byte> output) => Expand(record, output, 0);

    private int Expand(ReadOnlySpan<byte> record, Span<byte> output, int depth) {
        if (record.Length > output.Length * 4 + 4)
            throw InvalidTable("compressed record size");
        int written = 0;
        int bits = record.Length * 8;
        for (int bit = 0; bit < bits;) {
            _token.ThrowIfCancellationRequested();
            uint window = PeekCode(record, bit);
            uint prefix = _prefixes[window >> 24];
            int length = (int)(prefix & 31);
            uint highest = prefix >> 8;
            if ((prefix & 0x80) == 0) {
                // In the long-code range, the first length whose lower bound
                // is met determines the phrase. Codes are read MSB first.
                while (length < 32 && (window >> (32 - length)) < _bounds[length].Lowest)
                    length++;
                highest = _bounds[length].Highest;
            }
            if (length > bits - bit) break; // The final byte is padded to a byte boundary.
            bit += length;
            uint code = window >> (32 - length);
            if (((prefix & 0x80) == 0 && code < _bounds[length].Lowest) ||
                code > highest || highest - code >= _phrases.Count)
                throw InvalidTable("HUFF code without a CDIC phrase");
            written += WritePhrase(_phrases[(int)(highest - code)], output.Slice(written), depth);
        }
        return written;
    }

    private int WritePhrase(Phrase phrase, Span<byte> output, int depth) {
        if (phrase.Literal) {
            if (phrase.Bytes.Length > output.Length) throw InvalidTable("decoded record size");
            phrase.Bytes.AsSpan().CopyTo(output);
            return phrase.Bytes.Length;
        }
        if (phrase.Expanding || depth == MaximumPhraseDepth)
            throw InvalidTable("cyclic or deeply nested CDIC phrase");
        phrase.Expanding = true;
        int length = Expand(phrase.Bytes, output, depth + 1);
        if (length == 0) throw InvalidTable("empty decoded phrase");
        // Caching is optional. Every successful phrase emits at least one byte,
        // so uncached work is bounded by the output size and nesting depth.
        if (length <= MobiHeader.MaximumExpandedText - _cachedBytes) {
            _cachedBytes += length;
            phrase.Bytes = output.Slice(0, length).ToArray();
            phrase.Literal = true;
        }
        phrase.Expanding = false;
        return length;
    }

    private static uint PeekCode(ReadOnlySpan<byte> data, int bit) {
        int start = bit / 8;
        ulong window = 0;
        for (int i = 0; i < 5; i++)
            window = (window << 8) | (start + i < data.Length ? data[start + i] : 0U);
        return (uint)(window >> (8 - bit % 8));
    }

    private static InvalidDataException InvalidTable(string field) =>
        new InvalidDataException("The Mobipocket HUFF/CDIC stream has an invalid " + field + ".");
}
