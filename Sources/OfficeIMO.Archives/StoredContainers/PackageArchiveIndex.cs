using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Archives.LinuxPackages;
using OfficeIMO.Archives.Xar;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Indexes the independent members of one container: stored byte ranges, WIM resources or XAR heap data. The caller owns the seekable source.</summary>
internal sealed class PackageArchiveIndex {
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);
    private readonly Stream _source;
    private readonly ArchiveLimits _limits;
    private readonly ArchiveFormatKind _format;
    private readonly List<ArchiveEntry> _entries = new();
    private readonly List<(long Offset, uint? Checksum)> _payloads = new();
    private readonly Dictionary<int, IReadOnlyList<(long Offset, long Length)>> _splitPayloads = new();
    private WimResourceReader? _wim;
    private IReadOnlyList<WimResource?> _wimPayloads = Array.Empty<WimResource?>();
    private IReadOnlyList<XarData?>? _xar;
    // Where the container being read ends, when the source holds more than one.
    private long? _end;
    // Digests that an RPM header declares for its files, by ordinal.
    private readonly Dictionary<int, PackageHash> _digests = new();
    private long _metadataBytes;
    private long _declaredBytes;

    private PackageArchiveIndex(Stream source, ArchiveLimits limits, ArchiveFormatKind format) {
        _source = source;
        _limits = limits;
        _format = format;
        Entries = _entries.AsReadOnly();
    }

    internal IReadOnlyList<ArchiveEntry> Entries { get; }
    internal long Work { get; private set; }

    internal static PackageArchiveIndex Open(Stream source, ArchiveLimits limits, ArchiveFormatKind format,
        bool boundDeclaredMembers, CancellationToken token) {
        var index = new PackageArchiveIndex(source, limits, format);
        source.Position = 0;
        if (format == ArchiveFormatKind.Ar) ArArchiveDirectory.Read(index, token);
        else if (format == ArchiveFormatKind.Cpio) CpioArchiveDirectory.Read(index, token);
        else if (format == ArchiveFormatKind.Wim) (index._wim, index._wimPayloads) = WimArchiveDirectory.Read(index, token);
        else if (format == ArchiveFormatKind.Xar) index._xar = XarArchiveDirectory.Read(index, token);
        else Iso9660ArchiveDirectory.Read(index, token);
        if (boundDeclaredMembers) index.BoundDeclaredMembers(token);
        token.ThrowIfCancellationRequested();
        return index;
    }

    /// <summary>Indexes a decompressed RPM payload against the files its header lists. <paramref name="chargedWork"/> is the
    /// decompression work the operation budget has already admitted.</summary>
    internal static PackageArchiveIndex OpenRpm(Stream payload, ArchiveLimits limits, RpmFileTable files, long chargedWork,
        bool checksummed, bool boundDeclaredMembers, CancellationToken token) {
        var index = new PackageArchiveIndex(payload, limits, ArchiveFormatKind.Rpm) { Work = chargedWork, Checksummed = checksummed };
        payload.Position = 0;
        RpmPayloadDirectory.Read(index, files, token);
        if (boundDeclaredMembers) index.BoundDeclaredMembers(token);
        token.ThrowIfCancellationRequested();
        return index;
    }

    /// <summary>Indexes the decompressed payloads of a macOS installer package. <paramref name="chargedWork"/> is the work the
    /// operation budget has already admitted.</summary>
    internal static PackageArchiveIndex OpenInstaller(Stream payloads, ArchiveLimits limits, IReadOnlyList<InstallerPayload> parts,
        long chargedWork, bool checksummed, bool digested, bool boundDeclaredMembers, CancellationToken token) {
        var index = new PackageArchiveIndex(payloads, limits, ArchiveFormatKind.Pkg) {
            Work = chargedWork, Checksummed = checksummed, Digested = digested
        };
        foreach (InstallerPayload part in parts) {
            index.Position = part.Start;
            index._end = part.End;
            CpioArchiveDirectory.Read(index, token, part);
        }
        index._end = null;
        if (boundDeclaredMembers) index.BoundDeclaredMembers(token);
        token.ThrowIfCancellationRequested();
        return index;
    }

    /// <summary>Holds the declared sizes of all members to the entry and expansion limits.</summary>
    internal void BoundDeclaredMembers(CancellationToken token) {
        foreach (ArchiveEntry entry in Entries) {
            token.ThrowIfCancellationRequested();
            _limits.CheckEntry(entry.Length);
            ArchiveLimits.Add(ref _declaredBytes, entry.Length, _limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
        }
    }

    /// <summary>The path below the archive root that an entry's stored name stands for, or null for the root itself.</summary>
    internal static string? RelativeName(ArchiveFormatKind format, string name) => format switch {
        ArchiveFormatKind.Cpio or ArchiveFormatKind.Pkg => CpioArchiveDirectory.RelativeName(name),
        // Package paths are absolute; payload names spell them with or without the leading "./" or "/".
        ArchiveFormatKind.Rpm => LinuxPackageText.FileKey(name) is { Length: > 0 } key ? key : null,
        _ => name
    };

    internal long Position { get => _source.Position; set => _source.Position = value; }
    internal long Length => _end ?? _source.Length;
    internal int PathLength => _limits.PathLength;
    internal int PathDepth => _limits.Depth;
    internal long WindowLimit => _limits.Window;
    internal int EntryLimit => _limits.Entries;

    internal void AddMember(ArchiveEntry entry, IReadOnlyList<(long Offset, long Length)>? extents = null) {
        ArchiveLimits.Check(_entries.Count + 1L, _limits.Entries, nameof(ArchiveReaderOptions.MaxEntryCount));
        ChargeMetadata(256 + 2L * (entry.RawName.Length + (entry.LinkTarget?.Length ?? 0)));
        _limits.Operation.AdmitEntries(1);
        _entries.Add(entry);
        _payloads.Add((extents is { Count: > 0 } ? extents[0].Offset : 0, null));
        if (extents is { Count: > 1 }) _splitPayloads.Add(entry.Ordinal, extents);
    }

    internal void ChargeMetadata(long bytes) =>
        ArchiveLimits.Add(ref _metadataBytes, bytes, _limits.Metadata, nameof(ArchiveReaderOptions.MaxMetadataBytes));

    internal void ChargeWork(long bytes) {
        ArchiveLimits.Check(bytes, _limits.DecompressionWork.MaxBytes - Work, nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
        _limits.Operation.Decode(0, bytes);
        Work += bytes;
    }

    internal void Add(string name, long offset, long length, ArchiveEntryKind kind, DateTimeOffset? time, int mode,
        uint? checksum = null, string? linkTarget = null, ArchiveOwner? owner = null) {
        ArchiveLimits.Check(_entries.Count + 1L, _limits.Entries, nameof(ArchiveReaderOptions.MaxEntryCount));
        ChargeMetadata(256 + 2L * (name.Length + (linkTarget?.Length ?? 0)));
        _limits.Operation.AdmitEntries(1);
        ArchiveEntry entry = CreateEntry(_entries.Count, name, length, kind, time, mode, linkTarget);
        entry.Owner = owner;
        _entries.Add(entry);
        _payloads.Add((offset, checksum));
    }

    internal const string LinkChecksumDiagnostic = "CPIO_LINK_CHECKSUM";

    /// <summary>Marks the last added link as one whose stored target does not match its checksum.</summary>
    internal void MarkDamagedLink() {
        ArchiveEntry entry = _entries[_entries.Count - 1];
        _entries[entry.Ordinal] = CreateEntry(entry.Ordinal, entry.RawName, entry.Length, entry.Kind, entry.LastWriteTime,
            entry.UnixMode!.Value, entry.LinkTarget, entry.CompressedLength,
            new ArchiveDiagnostic(LinkChecksumDiagnostic, "The link target does not match its cpio checksum.", OfficeDiagnosticSeverity.Error));
        _entries[entry.Ordinal].Owner = entry.Owner;
    }

    internal long PayloadOffset(int ordinal) => _payloads[ordinal].Offset;

    /// <summary>The byte ranges that hold a member's payload, in order. A negative offset marks a range that reads as zeros.</summary>
    internal IReadOnlyList<(long Offset, long Length)> Extents(int ordinal) =>
        _splitPayloads.TryGetValue(ordinal, out var extents) ? extents : new[] { (_payloads[ordinal].Offset, Entries[ordinal].Length) };

    internal void MarkHardLink(int ordinal, string linkTarget) {
        ArchiveEntry entry = _entries[ordinal];
        _entries[ordinal] = CreateEntry(ordinal, entry.RawName, entry.Length, ArchiveEntryKind.HardLink, entry.LastWriteTime,
            entry.UnixMode!.Value, linkTarget);
        _entries[ordinal].Owner = entry.Owner;
    }

    /// <summary>Adds another range to the last member, whose content continues in the next record.</summary>
    internal void ExtendLastMember(long offset, long length) {
        ChargeMetadata(64);
        ArchiveEntry entry = _entries[_entries.Count - 1];
        if (!_splitPayloads.TryGetValue(entry.Ordinal, out var extents))
            _splitPayloads.Add(entry.Ordinal, extents = new List<(long, long)> { (_payloads[entry.Ordinal].Offset, entry.Length) });
        ((List<(long, long)>)extents).Add((offset, length));
        _entries[entry.Ordinal] = CreateEntry(entry.Ordinal, entry.RawName, checked(entry.Length + length), entry.Kind, entry.LastWriteTime,
            entry.UnixMode!.Value, entry.LinkTarget);
        _entries[entry.Ordinal].Owner = entry.Owner;
    }

    /// <summary>Replaces an entry with a fuller description of the same member.</summary>
    internal void SetMember(ArchiveEntry entry, PackageHash? digest) {
        ChargeMetadata(64 + 2L * ((entry.Owner?.UserName?.Length ?? 0) + (entry.Owner?.GroupName?.Length ?? 0)));
        _entries[entry.Ordinal] = entry;
        if (digest != null) _digests[entry.Ordinal] = digest;
    }

    internal static ArchiveEntry CreateEntry(int ordinal, string name, long length, ArchiveEntryKind kind,
        DateTimeOffset? time, int mode, string? linkTarget) => CreateEntry(ordinal, name, length, kind, time, mode, linkTarget, length);

    internal static ArchiveEntry CreateEntry(int ordinal, string name, long length, ArchiveEntryKind kind,
        DateTimeOffset? time, int mode, string? linkTarget, long? compressedLength,
        ArchiveDiagnostic? diagnostic = null) {
        diagnostic ??= kind is ArchiveEntryKind.File or ArchiveEntryKind.Directory ? null
            : new ArchiveDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
        return new ArchiveEntry(ordinal, name, null, name, length, null, null, null,
            ArchiveCompression.Stored, null, null, null, null, null, null, diagnostic, compressedLength: compressedLength, lastWriteTime: time,
            kind: kind, linkTarget: linkTarget, unixMode: mode);
    }

    /// <summary>The least work a read takes. bzip2, xz and LZMA data in a XAR charge their decoding on top.</summary>
    internal long WorkFor(int ordinal) => _xar?[ordinal] is { Compression: not ArchiveCompression.Stored } data
        ? checked(data.PackedSize + data.Size) : Entries[ordinal].Length;
    internal bool HasChecksum(int ordinal) => _payloads[ordinal].Checksum.HasValue;
    internal bool HasDigest(int ordinal) => _digests.ContainsKey(ordinal) || _wim != null && _wimPayloads[ordinal]?.Hash != null
        || _xar?[ordinal] is { } data && (data.Archived?.IsSupported == true || data.Extracted?.IsSupported == true);
    /// <summary>Whether a member can be read in place: nothing has to be decoded or checked first.</summary>
    internal bool IsStoredRange(int ordinal) => !HasChecksum(ordinal) && !HasDigest(ordinal)
        && _xar?[ordinal] is null or { Compression: ArchiveCompression.Stored };
    /// <summary>The integrity checks that a complete read of the member performs.</summary>
    internal ArchiveIntegrityChecks Checks(int ordinal) => ArchiveIntegrityChecks.Structure
        | (Checksummed || HasChecksum(ordinal) ? ArchiveIntegrityChecks.Checksum : ArchiveIntegrityChecks.None)
        | ((_digests.TryGetValue(ordinal, out PackageHash? digest) ? digest.IsSupported : Digested || HasDigest(ordinal)) ? ArchiveIntegrityChecks.Digest : ArchiveIntegrityChecks.None);
    /// <summary>Whether the payload was decompressed under a checksum when the archive was opened.</summary>
    private bool Checksummed { get; set; }
    /// <summary>Whether declared digests of the whole payload were verified when the archive was opened.</summary>
    private bool Digested { get; set; }
    /// <summary>Bytes a read adds to the expansion totals. An RPM or installer payload was already counted when it was decompressed.</summary>
    internal long ReadExpansion(int ordinal) => _format is ArchiveFormatKind.Rpm or ArchiveFormatKind.Pkg ? 0 : Entries[ordinal].Length;
    /// <summary>Bytes a read takes from the container, which is less than its expansion for a compressed resource.</summary>
    internal long ReadInput(int ordinal) => _format is ArchiveFormatKind.Rpm or ArchiveFormatKind.Pkg ? 0 : Entries[ordinal].CompressedLength ?? Entries[ordinal].Length;

    internal void ReservePayload(int ordinal, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        long bytes = Entries[ordinal].Length;
        ArchiveLimits.Check(WorkFor(ordinal), _limits.DecompressionWork.MaxBytes - Work,
            nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
        _limits.Operation.ReserveRead(bytes, ReadExpansion(ordinal), WorkFor(ordinal));
        Work += WorkFor(ordinal);
    }

    /// <summary>Copies one pre-admitted member into a private sink. Callers publish the sink only after verification succeeds.</summary>
    internal void CopyPayload(int ordinal, Stream destination, byte[] buffer, CancellationToken token) {
        if (_wim != null) {
            if (_wimPayloads[ordinal] is { } resource) _wim.Copy(resource, destination, token);
        } else if (_xar != null) {
            var budget = new ArchiveBlockBudget(_limits, Work, expansionReserved: true);
            try { CopyEncoded(ordinal, destination, budget, token); }
            finally { Work += budget.Work; }
        } else if (_splitPayloads.TryGetValue(ordinal, out var extents)) {
            foreach (var extent in extents) CopyExtent(extent.Offset, extent.Length, null, null, destination, buffer, token);
        } else {
            var (offset, expected) = _payloads[ordinal];
            PackageHash? digest = _digests.TryGetValue(ordinal, out PackageHash? declared) ? declared : null;
            using IncrementalHash? hash = digest?.Start();
            CopyExtent(offset, Entries[ordinal].Length, expected, hash, destination, buffer, token);
            if (hash != null && !digest!.Matches(hash)) throw digest.Mismatch("The member " + Entries[ordinal].RawName);
        }
        token.ThrowIfCancellationRequested();
    }

    /// <summary>Decodes and checks one XAR member whose <see cref="WorkFor"/> the caller has charged. Further work goes to <paramref name="budget"/>.</summary>
    internal void CopyEncoded(int ordinal, Stream destination, ArchiveBlockBudget budget, CancellationToken token) {
        if (_xar![ordinal] is { } data) XarMemberReader.Copy(this, data, destination, _limits, budget, token);
    }

    internal SeekableReadWindowStream OpenWindow(long offset, long length, CancellationToken token) {
        CheckSpan(offset, length);
        return new SeekableReadWindowStream(_source, offset, length, cancellationToken: token);
    }

    private void CopyExtent(long offset, long remaining, uint? expected, IncrementalHash? hash, Stream destination, byte[] buffer,
        CancellationToken token) {
        if (offset < 0) {
            // An unrecorded UDF extent reads as zeros.
            Array.Clear(buffer, 0, buffer.Length);
            for (; remaining > 0; remaining -= Math.Min(buffer.Length, remaining)) {
                token.ThrowIfCancellationRequested();
                destination.Write(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            }
            return;
        }
        Position = offset;
        uint checksum = 0;
        while (remaining > 0) {
            token.ThrowIfCancellationRequested();
            int count = (int)Math.Min(buffer.Length, remaining);
            Fill(buffer, count, token);
            if (expected.HasValue) {
                for (int i = 0; i < count; i++) checksum = unchecked(checksum + buffer[i]);
            }
            hash?.AppendData(buffer, 0, count);
            destination.Write(buffer, 0, count);
            remaining -= count;
        }
        if (expected.HasValue && expected.Value != checksum) throw Corrupt(offset, "the declared cpio byte-sum checksum");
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
            ArchiveLimits.Check(name.Length, _limits.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
            return name;
        } catch (DecoderFallbackException error) {
            throw ArchiveCorruption.Create(FormatName, offset, "a UTF-8 name", error);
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

    internal OfficeInvalidFileException Corrupt(long offset, string expected) => ArchiveCorruption.Create(FormatName, offset, expected);
    private string FormatName => _format switch { ArchiveFormatKind.Ar => "ar", ArchiveFormatKind.Cpio => "cpio",
        ArchiveFormatKind.Rpm => "RPM payload", ArchiveFormatKind.Pkg => "installer payload", ArchiveFormatKind.Xar => XarArchiveDirectory.FormatName, ArchiveFormatKind.Wim => WimArchiveDirectory.FormatName, _ => "ISO 9660" };
}
