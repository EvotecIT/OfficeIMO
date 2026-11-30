using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Indexes stored members in one ar or ASCII cpio container. The caller owns the seekable source.</summary>
internal sealed class PackageArchiveIndex {
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);
    private readonly Stream _source;
    private readonly ArchiveLimits _limits;
    private readonly ArchiveFormat _format;
    private readonly List<ArchiveInspectionEntry> _entries = new();
    private readonly List<(long Offset, uint? Checksum)> _payloads = new();
    private long _metadataBytes;
    private long _physicalRecords;
    private long _declaredBytes;

    private PackageArchiveIndex(Stream source, ArchiveLimits limits, ArchiveFormat format) {
        _source = source;
        _limits = limits;
        _format = format;
        Entries = _entries.AsReadOnly();
    }

    internal IReadOnlyList<ArchiveInspectionEntry> Entries { get; }
    internal long Work { get; private set; }

    internal static PackageArchiveIndex Open(Stream source, ArchiveLimits limits, ArchiveFormat format,
        bool boundDeclaredMembers, CancellationToken token) {
        var index = new PackageArchiveIndex(source, limits, format);
        source.Position = 0;
        if (format == ArchiveFormat.Ar) ArArchiveDirectory.Read(index, token);
        else CpioArchiveDirectory.Read(index, token);
        if (boundDeclaredMembers) {
            foreach (ArchiveInspectionEntry entry in index.Entries) {
                token.ThrowIfCancellationRequested();
                limits.CheckEntry(entry.Length);
                ArchiveLimits.Add(ref index._declaredBytes, entry.Length, limits.Expanded, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
            }
        }
        token.ThrowIfCancellationRequested();
        return index;
    }

    internal long Position { get => _source.Position; set => _source.Position = value; }
    internal long Length => _source.Length;
    internal int PathLength => _limits.PathLength;

    internal void AdmitRecord(int fixedHeaderSize) {
        ArchiveLimits.Add(ref _physicalRecords, 1, _limits.Entries, nameof(ArchiveInspectionOptions.MaxEntryCount));
        ChargeWork(fixedHeaderSize);
    }

    internal void ChargeMetadata(long bytes) =>
        ArchiveLimits.Add(ref _metadataBytes, bytes, _limits.Metadata, nameof(ArchiveInspectionOptions.MaxMetadataBytes));

    internal void ChargeWork(long bytes) {
        ArchiveLimits.Check(bytes, _limits.DecompressionWork.MaximumBytes - Work, nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.Decode(0, bytes);
        Work += bytes;
    }

    internal void Add(string name, long offset, long length, ArchiveEntryKind kind, DateTimeOffset? time, int mode,
        uint? checksum = null, string? linkTarget = null) {
        ChargeMetadata(256 + 2L * (name.Length + (linkTarget?.Length ?? 0)));
        _limits.Operation.AdmitEntries(1);
        _entries.Add(CreateEntry(_entries.Count, name, length, kind, time, mode, linkTarget));
        _payloads.Add((offset, checksum));
    }

    internal long PayloadOffset(int ordinal) => _payloads[ordinal].Offset;

    internal void MarkHardLink(int ordinal, string linkTarget) {
        ArchiveInspectionEntry entry = _entries[ordinal];
        _entries[ordinal] = CreateEntry(ordinal, entry.RawName, entry.Length, ArchiveEntryKind.HardLink, entry.LastWriteTime,
            entry.UnixMode!.Value, linkTarget);
    }

    private static ArchiveInspectionEntry CreateEntry(int ordinal, string name, long length, ArchiveEntryKind kind,
        DateTimeOffset? time, int mode, string? linkTarget) {
        ArchiveInspectionDiagnostic? diagnostic = kind is ArchiveEntryKind.File or ArchiveEntryKind.Directory ? null
            : new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
        return new ArchiveInspectionEntry(ordinal, name, null, name, length, null, null, null,
            ArchiveCompression.Store, null, null, null, null, null, null, diagnostic, compressedLength: length, lastWriteTime: time,
            kind: kind, linkTarget: linkTarget, unixMode: mode);
    }

    internal long WorkFor(int ordinal) => Entries[ordinal].Length;
    internal bool HasChecksum(int ordinal) => _payloads[ordinal].Checksum.HasValue;

    internal void ReservePayload(int ordinal, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        long bytes = Entries[ordinal].Length;
        ArchiveLimits.Check(WorkFor(ordinal), _limits.DecompressionWork.MaximumBytes - Work,
            nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.ReserveRead(bytes, bytes, WorkFor(ordinal));
        Work += WorkFor(ordinal);
    }

    /// <summary>Copies one pre-admitted member into a private sink. Callers publish the sink only after verification succeeds.</summary>
    internal void CopyPayload(int ordinal, Stream destination, byte[] buffer, CancellationToken token) {
        var (offset, expected) = _payloads[ordinal];
        Position = offset;
        long remaining = Entries[ordinal].Length;
        uint checksum = 0;
        while (remaining > 0) {
            token.ThrowIfCancellationRequested();
            int count = (int)Math.Min(buffer.Length, remaining);
            Fill(buffer, count, token);
            if (expected.HasValue) {
                for (int i = 0; i < count; i++) checksum = unchecked(checksum + buffer[i]);
            }
            destination.Write(buffer, 0, count);
            remaining -= count;
        }
        if (expected.HasValue && expected.Value != checksum) throw Corrupt(offset, "the declared cpio byte-sum checksum");
        token.ThrowIfCancellationRequested();
    }

    internal void Fill(byte[] buffer, int count, CancellationToken token) {
        CheckSpan(Position, count);
        int read = 0;
        while (read < count) {
            token.ThrowIfCancellationRequested();
            int next = _source.Read(buffer, read, count - read);
            if (next == 0) throw Corrupt(Position, "the complete declared data range");
            read += next;
        }
    }

    internal void CheckSpan(long start, long length) {
        if (start > Length || length > Length - start) throw Corrupt(start, "a complete in-bounds data range");
    }

    internal string DecodeName(byte[] data, int start, int count, long offset) {
        if (count == 0 || Array.IndexOf(data, (byte)0, start, count) >= 0) throw Corrupt(offset, "a nonempty name without embedded NUL");
        try {
            string name = StrictUtf8.GetString(data, start, count);
            ArchiveLimits.Check(name.Length, _limits.PathLength, nameof(ArchiveInspectionOptions.MaxPathLength));
            return name;
        } catch (DecoderFallbackException error) {
            throw new ArchiveCorruptionException(FormatName, offset, "a UTF-8 name", error);
        }
    }

    internal long Number(byte[] field, int start, int count, int radix, long offset, bool allowBlank = false) {
        int end = start + count;
        if (allowBlank) {
            while (start < end && field[start] == ' ') start++;
            while (end > start && field[end - 1] == ' ') end--;
            if (start == end) return 0;
        }
        long result = 0;
        for (int i = start; i < end; i++) {
            int digit = field[i] switch {
                >= (byte)'0' and <= (byte)'9' => field[i] - '0',
                >= (byte)'a' and <= (byte)'f' => field[i] - 'a' + 10,
                >= (byte)'A' and <= (byte)'F' => field[i] - 'A' + 10,
                _ => radix
            };
            if (digit >= radix || result > (long.MaxValue - digit) / radix) throw Corrupt(offset, "an in-range base-" + radix + " number");
            result = result * radix + digit;
        }
        return result;
    }

    internal ArchiveCorruptionException Corrupt(long offset, string expected) => new(FormatName, offset, expected);
    private string FormatName => _format == ArchiveFormat.Ar ? "ar" : "cpio";
}
