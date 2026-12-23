namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>One RPM header structure: an index of tagged entries and the data store they point into. Every access is
/// checked against the store, and every decoded array counts towards MaxMetadataBytes.</summary>
internal sealed class RpmHeader {
    private const int IntroSize = 16;
    private const int EntrySize = 16;
    private static readonly byte[] Magic = { 0x8e, 0xad, 0xe8, 0x01, 0, 0, 0, 0 };
    private readonly Dictionary<int, Entry> _entries = new();
    private readonly MetadataBudget _budget;
    private readonly int _store;
    private readonly int _storeLength;

    /// <summary>MaxMetadataBytes shared by everything read from one package.</summary>
    internal sealed class MetadataBudget(ArchiveLimits limits) {
        private long _used;
        internal long Remaining => limits.Metadata - _used;
        internal void Charge(long bytes) =>
            ArchiveLimits.Add(ref _used, bytes, limits.Metadata, nameof(ArchiveReaderOptions.MaxMetadataBytes));
    }

    private enum Type { Null, Char, Int8, Int16, Int32, Int64, String, Binary, StringArray, I18NString }

    private readonly struct Entry(Type type, int offset, uint count) {
        internal Type Type { get; } = type;
        internal int Offset { get; } = offset;
        internal uint Count { get; } = count;
    }

    private RpmHeader(byte[] bytes, long start, int entries, MetadataBudget budget, CancellationToken token) {
        Bytes = bytes; Start = start; _budget = budget;
        _store = IntroSize + entries * EntrySize;
        _storeLength = bytes.Length - _store;
        for (int index = 0; index < entries; index++) {
            token.ThrowIfCancellationRequested();
            int at = IntroSize + index * EntrySize;
            uint tag = Read32(at), type = Read32(at + 4), offset = Read32(at + 8), count = Read32(at + 12);
            if (type > (uint)Type.I18NString) throw Corrupt(at + 4, "a header data type through 9");
            if (offset > (uint)_storeLength) throw Corrupt(at + 8, "an offset inside the header data");
            int size = (Type)type switch {
                Type.Int16 => 2, Type.Int32 => 4, Type.Int64 => 8, Type.Null => 0, _ => 1
            };
            // Strings take at least their terminator, so a count is always bounded by the bytes that remain.
            if ((ulong)count * (ulong)size > (ulong)(_storeLength - (int)offset)) throw Corrupt(at + 12, "a value count inside the header data");
            if (tag > int.MaxValue) throw Corrupt(at, "a nonnegative header tag");
            if (_entries.ContainsKey((int)tag)) throw Corrupt(at, "each header tag once");
            _entries.Add((int)tag, new Entry((Type)type, (int)offset, count));
        }
    }

    /// <summary>The complete structure as stored, which the header digests cover.</summary>
    internal byte[] Bytes { get; }
    internal long Start { get; }
    internal long End => Start + Bytes.Length;

    internal static RpmHeader Read(Stream source, long start, MetadataBudget budget, CancellationToken token) {
        var intro = new byte[IntroSize];
        ReadSpan(source, start, intro, token);
        if (!intro.AsSpan(0, Magic.Length).SequenceEqual(Magic)) throw ArchiveCorruption.Create("RPM", start, "a version 1 header structure");
        long entries = Read32(intro, 8), store = Read32(intro, 12);
        long size = IntroSize + entries * EntrySize + store;
        if (size > source.Length - start) throw ArchiveCorruption.Create("RPM", start + 8, "a header that ends inside the package");
        // The index also becomes a lookup table.
        budget.Charge(size + entries * 48);
        ArchiveLimits.Check(size, 0x7FFFFFC7, nameof(ArchiveReaderOptions.MaxMetadataBytes));
        var bytes = new byte[size];
        ReadSpan(source, start, bytes, token);
        return new RpmHeader(bytes, start, (int)entries, budget, token);
    }

    /// <summary>Checks that the main header's immutable region, when it has one, spans the whole index, as the format requires
    /// of a package file. Tags outside the region would not belong to what the producer built.</summary>
    internal void CheckRegion() {
        const int tag = RpmTag.ImmutableRegion;
        if (!_entries.TryGetValue(tag, out Entry region)) return;
        int trailer = _store + region.Offset;
        if (region.Type != Type.Binary || region.Count != EntrySize || Read32(trailer) != tag
            || Read32(trailer + 4) != (uint)Type.Binary || Read32(trailer + 12) != EntrySize
            || unchecked(-(int)Read32(trailer + 8)) != _store - IntroSize)
            throw Corrupt(trailer, "an immutable region that covers the whole header");
    }

    internal bool Has(int tag) => _entries.ContainsKey(tag);

    /// <summary>The first string of a STRING, STRING_ARRAY or I18NSTRING entry, or null without the tag.</summary>
    internal string? Text(int tag) {
        if (RawText(tag) is not { } raw) return null;
        return LinuxPackageText.Decode(raw, 0, raw.Length);
    }

    /// <summary>The first string's bytes, or null without the tag.</summary>
    internal byte[]? RawText(int tag) {
        if (!_entries.TryGetValue(tag, out Entry entry) || entry.Count == 0) return null;
        RequireStrings(tag, entry);
        int start = _store + entry.Offset;
        int length = StringLength(start);
        _budget.Charge(length);
        return Bytes.AsSpan(start, length).ToArray();
    }

    /// <summary>All strings of an entry as descriptive text; empty without the tag.</summary>
    internal string[] Texts(int tag, CancellationToken token) => Strings(tag, token, (start, length) => LinuxPackageText.Decode(Bytes, start, length));

    /// <summary>All strings of an entry as file names, which must be valid UTF-8.</summary>
    internal string[] Names(int tag, CancellationToken token) =>
        Strings(tag, token, (start, length) => LinuxPackageText.DecodeName(Bytes, start, length, "RPM", Start + start));

    /// <summary>Charges metadata that is built from the header's strings.</summary>
    internal void Charge(long bytes) => _budget.Charge(bytes);

    /// <summary>All strings of an entry as stored bytes.</summary>
    internal byte[][] RawTexts(int tag, CancellationToken token) =>
        Strings(tag, token, (start, length) => Bytes.AsSpan(start, length).ToArray());

    private T[] Strings<T>(int tag, CancellationToken token, Func<int, int, T> decode) {
        if (!_entries.TryGetValue(tag, out Entry entry)) return Array.Empty<T>();
        RequireStrings(tag, entry);
        // The count was checked against the store, so this array is no larger than the header times a pointer.
        _budget.Charge(8L * entry.Count);
        var result = new T[entry.Count];
        int position = _store + entry.Offset;
        for (int index = 0; index < result.Length; index++) {
            if ((index & 1023) == 0) token.ThrowIfCancellationRequested();
            int length = StringLength(position);
            _budget.Charge(length);
            result[index] = decode(position, length);
            position += length + 1;
        }
        return result;
    }

    private int StringLength(int start) {
        int end = start >= Bytes.Length ? -1 : Array.IndexOf(Bytes, (byte)0, start);
        return end < 0 ? throw Corrupt(Math.Min(start, Bytes.Length), "a NUL-terminated string inside the header data") : end - start;
    }

    /// <summary>All values of an integer entry, which RPM defines as unsigned; empty without the tag.</summary>
    internal long[] Numbers(int tag, CancellationToken token) {
        if (!_entries.TryGetValue(tag, out Entry entry)) return Array.Empty<long>();
        int size = entry.Type switch {
            Type.Char or Type.Int8 => 1, Type.Int16 => 2, Type.Int32 => 4, Type.Int64 => 8,
            _ => throw Corrupt(_store + entry.Offset, "integer values for tag " + tag)
        };
        _budget.Charge(8L * entry.Count);
        token.ThrowIfCancellationRequested();
        var result = new long[entry.Count];
        int position = _store + entry.Offset;
        for (int index = 0; index < result.Length; index++) {
            ulong value = 0;
            for (int i = 0; i < size; i++) value = value << 8 | Bytes[position++];
            if (value > long.MaxValue) throw Corrupt(position - size, "a value below 2^63");
            result[index] = (long)value;
        }
        return result;
    }

    internal long? Number(int tag, CancellationToken token) => Numbers(tag, token) is { Length: > 0 } values ? values[0] : null;

    internal byte[]? Binary(int tag) {
        if (!_entries.TryGetValue(tag, out Entry entry)) return null;
        if (entry.Type != Type.Binary) throw Corrupt(_store + entry.Offset, "binary data for tag " + tag);
        _budget.Charge(entry.Count);
        return Bytes.AsSpan(_store + entry.Offset, (int)entry.Count).ToArray();
    }

    private void RequireStrings(int tag, Entry entry) {
        if (entry.Type is not (Type.String or Type.StringArray or Type.I18NString))
            throw Corrupt(_store + entry.Offset, "text for tag " + tag);
    }

    internal OfficeInvalidFileException Corrupt(long relative, string expected) => ArchiveCorruption.Create("RPM", Start + relative, expected);

    private uint Read32(int offset) => offset <= Bytes.Length - 4 ? Read32(Bytes, offset) : throw Corrupt(Bytes.Length, "a complete header structure");

    private static uint Read32(byte[] bytes, int offset) =>
        (uint)(bytes[offset] << 24 | bytes[offset + 1] << 16 | bytes[offset + 2] << 8 | bytes[offset + 3]);

    internal static void ReadSpan(Stream source, long start, byte[] buffer, CancellationToken token) {
        if (start > source.Length || buffer.Length > source.Length - start)
            throw ArchiveCorruption.Create("RPM", source.Length, "a complete package");
        source.Position = start;
        int total = 0;
        while (total < buffer.Length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, total, Math.Min(81920, buffer.Length - total));
            if (read <= 0) throw ArchiveCorruption.Create("RPM", start + total, "a complete package");
            total += read;
        }
    }
}
