using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    private TarSource? _tar;
    private List<TarArchiveEntry>? _tarMembers;
    private long _tarWorkBytes;
    // Work that member reads charged through the seek table, without the streams OpenRead handed out.
    private long _seekableReadWork;
    private bool _seekableFramesChecksummed;
    private HashSet<int>? _reservedTarOrdinals;

    private IReadOnlyList<ArchiveEntry> ReadTarInventory(TarSource source, StreamCodec codec, string? name, bool boundDeclaredMembers,
        CancellationToken token) {
        if (!source.IsTar) {
            string memberName = StreamCodecs.FileName(codec, source.StoredName, name);
            long size = source.Stream.Length;
            _limits.CheckEntry(size);
            bool lzmaAlone = codec == StreamCodec.LzmaAlone;
            if (!lzmaAlone) _limits.Operation.AdmitEntries(1);
            return Array.AsReadOnly(new[] { TarEntry(0, memberName, size, ArchiveEntryKind.File, source.GZip?.ModificationTime,
                null, null, lzmaAlone ? InputLength : null, lzmaAlone ? ArchiveCompression.Lzma : ArchiveCompression.Stored) });
        }

        List<TarArchiveEntry> listing = source.ReadDirectory(_limits, token,
            checkEntrySize: !_limits.DeferTarEntrySizeLimitUntilRead);
        var entries = new ArchiveEntry[listing.Count];
        _tarMembers = listing;
        long expanded = 0;
        foreach (TarArchiveEntry member in listing) {
            token.ThrowIfCancellationRequested();
            if (boundDeclaredMembers)
                ArchiveLimits.Add(ref expanded, member.Length, _limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
            entries[member.Ordinal] = TarEntry(member.Ordinal, member.Name, member.Length, member.Kind,
                member.LastWriteTime, member.LinkTarget, member.Mode, source.Compressed ? null : member.BodySize, owner: member.Owner);
        }
        return Array.AsReadOnly(entries);
    }

    /// <summary>A TAR member's uninterpreted pax records, for rewriting it.</summary>
    internal byte[]? TarExtensions(int ordinal) => _tarMembers?[ordinal].Extensions;

    private static ArchiveEntry TarEntry(int ordinal, string name, long size, ArchiveEntryKind kind,
        DateTimeOffset? time, string? linkTarget, int? mode, long? compressedLength, ArchiveCompression compression = ArchiveCompression.Stored,
        ArchiveOwner? owner = null) {
        ArchiveInspectionDiagnostic? diagnostic = kind is ArchiveEntryKind.File or ArchiveEntryKind.Directory ? null
            : new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
        return new ArchiveEntry(ordinal, name, null, name, size, null, null, null,
            compression, null, null, null, null, null, null, diagnostic, compressedLength: compressedLength,
            lastWriteTime: time, kind: kind, linkTarget: linkTarget, unixMode: mode) { Owner = owner };
    }

    // Wrapped input is decoded at inventory time. Sparse holes are expanded only when the member is read.
    // A file read through its seek table charges each frame's decoded bytes as it decodes them, so nothing is reserved here.
    private long TarReadExpansion(ArchiveEntry entry) => _tar!.SeekTable != null ? 0
        : _tarMembers?[entry.Ordinal].ReadExpansion(_tar.Compressed) ?? (_tar.Compressed ? 0 : entry.Length);

    // The bytes a read decodes: a seekable file decodes all of its frames even though it reserves nothing ahead of them.
    private long TarDecodedBytes(ArchiveEntry entry) => _tar!.SeekTable != null ? entry.Length : TarReadExpansion(entry);

    private Stream OpenTarPayload(ArchiveEntry entry, CancellationToken token) =>
        _tarMembers?[entry.Ordinal].OpenPayload(_tar!.Stream, token)
        // A seekable file gets its own view, so this operation's token reaches the frame being decoded.
        ?? (_tar!.SeekTable is { } table
            ? new ZstandardSeekableStream(_snapshot!, table, _limits, _tar.SeekableWork!, ownsSource: false, token)
            : new SeekableReadWindowStream(_tar.Stream, 0, entry.Length, cancellationToken: token));

    /// <summary>Returns a member that needs no decoding or checking from a shared range of the TAR, or null.</summary>
    private ArchiveMemberContent? ShareTarMember(ArchiveEntry entry, ArchiveMemberRanges ranges, CancellationToken token) {
        TarArchiveEntry member = _tarMembers![entry.Ordinal];
        if (member.Kind != ArchiveEntryKind.File || member.IsSparse || member.Digest != null
            || !ranges.TryGet(member.DataOffset, entry.Length, token, out ArraySegment<byte> held)) return null;
        if (_reservedTarOrdinals?.Remove(entry.Ordinal) != true) ReserveTarRead(entry);
        return new ArchiveMemberContent(held);
    }

    private Stream OpenTarMember(int ordinal, CancellationToken token) {
        ArchiveEntry entry = Entries[ordinal];
        ArchiveLimits.Check(entry.Length, int.MaxValue, nameof(ArchiveReaderOptions.MaxEntryBytes));
        if (_reservedTarOrdinals?.Remove(ordinal) != true) ReserveTarRead(entry);
        byte[] bytes = ArchiveBuffers.Allocate((int)entry.Length);
        using var payload = OpenTarPayload(entry, token);
        TarArchiveContent.ReadExactly(payload, bytes, token);
        RecordSeekableRead(payload);
        return new ArchiveMemberContent(bytes);
    }

    private void CopyTarMember(int ordinal, Stream destination, CancellationToken token, bool reserved = false) {
        ArchiveEntry entry = Entries[ordinal];
        if (!reserved) ReserveTarRead(entry);
        using var input = OpenTarPayload(entry, token);
        Copy(input, destination, token);
        RecordSeekableRead(input);
        if (input.Position != entry.Length) throw ArchiveCorruption.Create("Archive member ended before its declared size.");
    }

    private void RecordSeekableRead(Stream payload) {
        if (payload is not ZstandardSeekableStream seekable) return;
        _seekableReadWork += seekable.ChargedWork;
        _seekableFramesChecksummed = seekable.FramesChecksummed;
    }

    // Reader can skip unselected TAR payloads, but must admit its selected set before publishing any chunks.
    internal void ReserveTarSelection(IEnumerable<ArchiveEntry> entries, CancellationToken token) {
        lock (_gate) {
            ThrowIfDisposed();
            if (_tar == null) return;
            if (_reservedTarOrdinals != null) throw new InvalidOperationException("A TAR selection is already reserved.");
            var ordinals = new HashSet<int>();
            long selected = 0, expanded = 0;
            foreach (ArchiveEntry entry in entries) {
                token.ThrowIfCancellationRequested();
                if (!entry.CanRead || !ordinals.Add(entry.Ordinal)) continue;
                _limits.CheckEntry(entry.Length);
                ArchiveLimits.Add(ref selected, entry.Length, _limits.Expanded - _readBytes, nameof(ArchiveReaderOptions.MaxExpandedBytes));
                expanded += TarReadExpansion(entry);
            }
            long work = SeekableReadWork(selected);
            ArchiveLimits.Check(work, _limits.DecompressionWork.MaxBytes - _tarWorkBytes,
                nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
            token.ThrowIfCancellationRequested();
            _limits.Operation.ReserveRead(selected, expanded, work);
            _readBytes += selected;
            _tarWorkBytes += work;
            _reservedTarOrdinals = ordinals;
        }
    }

    private void ReserveTarRead(ArchiveEntry entry) {
        _limits.CheckEntry(entry.Length);
        ArchiveLimits.Check(entry.Length, _limits.Expanded - _readBytes, nameof(ArchiveReaderOptions.MaxExpandedBytes));
        long work = SeekableReadWork(entry.Length);
        ArchiveLimits.Check(work, _limits.DecompressionWork.MaxBytes - _tarWorkBytes,
            nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
        _limits.Operation.ReserveRead(entry.Length, TarReadExpansion(entry), work);
        _readBytes += entry.Length;
        _tarWorkBytes += work;
    }

    // A file read through its seek table charges the frames as they are decoded, so nothing is reserved up front.
    private long SeekableReadWork(long length) => _tar?.SeekTable != null ? 0 : length;

    private ArchiveReadBatch ReadIndependentBatch(IReadOnlyList<int> ordinals, long maximum, CancellationToken token) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        ArchiveReadPlan plan = PlanRead(ordinals, token);
        ArchiveLimits.Check(plan.SelectedBytes, maximum, "maxSelectedBytes");
        ArchiveLimits.Check(plan.SelectedBytes, _limits.Expanded - _readBytes, nameof(ArchiveReaderOptions.MaxExpandedBytes));
        ArchiveLimits.Check(plan.DecompressionWorkBytes, _limits.DecompressionWork.MaxBytes - (_rarLegacy?.Work ?? _package?.Work ?? _tarWorkBytes),
            nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
        _limits.Operation.CheckRead(plan.SelectedBytes, plan.DecodedBytes, plan.DecompressionWorkBytes);

        ArchiveMemberRanges? ranges = _tar is { IsTar: true } tar ? ArchiveMemberRanges.For(tar.Stream, plan.SelectedBytes) : null;
        var members = new List<ArchiveReadMember>(plan.Entries.Count);
        long legacyWorkBefore = _rarLegacy?.Work ?? 0, workBefore = MemberReadWork;
        try {
            foreach (ArchiveEntry entry in plan.Entries) {
                token.ThrowIfCancellationRequested();
                members.Add(new ArchiveReadMember(entry, (ranges == null ? null : ShareTarMember(entry, ranges, token))
                    ?? OpenMember(entry.Ordinal, token, allowSpill: false)));
            }
            token.ThrowIfCancellationRequested();
            // Members are decoded before this returns, so the work their frames charged is measured rather than planned.
            long work = _rarLegacy is { } legacy ? legacy.Work - legacyWorkBefore
                : _tar != null ? MemberReadWork - workBefore : plan.DecompressionWorkBytes;
            return new ArchiveReadBatch(members, plan.SelectedBytes, plan.DecodedBytes, work);
        } catch {
            foreach (ArchiveReadMember member in members) member.Content.Dispose();
            throw;
        }
    }
}
