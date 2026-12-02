using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    private TarSource? _tar;
    private List<TarArchiveEntry>? _tarMembers;
    private long _tarWorkBytes;
    private HashSet<int>? _reservedTarOrdinals;

    private IReadOnlyList<ArchiveInspectionEntry> ReadTarInventory(TarSource source, StreamCodec codec, string? name, bool boundDeclaredMembers,
        CancellationToken token) {
        if (!source.IsTar) {
            string memberName = StreamCodecs.FileName(codec, source.StoredName, name);
            long size = source.Stream.Length;
            _limits.CheckEntry(size);
            bool lzmaAlone = codec == StreamCodec.LzmaAlone;
            if (!lzmaAlone) _limits.Operation.AdmitEntries(1);
            return Array.AsReadOnly(new[] { TarEntry(0, memberName, size, ArchiveEntryKind.File, source.GZip?.ModificationTime,
                null, null, lzmaAlone ? InputLength : null, lzmaAlone ? ArchiveCompression.Lzma : ArchiveCompression.Store) });
        }

        List<TarArchiveEntry> listing = TarArchiveContent.ReadDirectory(source.Stream, _limits, token,
            checkEntrySize: !_limits.DeferTarEntrySizeLimitUntilRead);
        var entries = new ArchiveInspectionEntry[listing.Count];
        _tarMembers = listing;
        long expanded = 0;
        foreach (TarArchiveEntry member in listing) {
            token.ThrowIfCancellationRequested();
            if (boundDeclaredMembers)
                ArchiveLimits.Add(ref expanded, member.Length, _limits.Expanded, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
            entries[member.Ordinal] = TarEntry(member.Ordinal, member.Name, member.Length, member.Kind,
                member.LastWriteTime, member.LinkTarget, member.Mode, source.Compressed ? null : member.BodySize);
        }
        return Array.AsReadOnly(entries);
    }

    private static ArchiveInspectionEntry TarEntry(int ordinal, string name, long size, ArchiveEntryKind kind,
        DateTimeOffset? time, string? linkTarget, int? mode, long? compressedLength, ArchiveCompression compression = ArchiveCompression.Store) {
        ArchiveInspectionDiagnostic? diagnostic = kind is ArchiveEntryKind.File or ArchiveEntryKind.Directory ? null
            : new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
        return new ArchiveInspectionEntry(ordinal, name, null, name, size, null, null, null,
            compression, null, null, null, null, null, null, diagnostic, compressedLength: compressedLength,
            lastWriteTime: time, kind: kind, linkTarget: linkTarget, unixMode: mode);
    }

    // Wrapped input is decoded at inventory time. Sparse holes are expanded only when the member is read.
    private long TarReadExpansion(ArchiveInspectionEntry entry) =>
        _tarMembers?[entry.Ordinal].ReadExpansion(_tar!.Compressed) ?? (_tar!.Compressed ? 0 : entry.Length);

    private Stream OpenTarPayload(ArchiveInspectionEntry entry, CancellationToken token) =>
        _tarMembers?[entry.Ordinal].OpenPayload(_tar!.Stream, token)
        ?? new SeekableReadWindowStream(_tar!.Stream, 0, entry.Length, cancellationToken: token);

    private Stream OpenTarMember(int ordinal, CancellationToken token) {
        ArchiveInspectionEntry entry = Entries[ordinal];
        ArchiveLimits.Check(entry.Length, int.MaxValue, nameof(ArchiveInspectionOptions.MaxEntryBytes));
        if (_reservedTarOrdinals?.Remove(ordinal) != true) ReserveTarRead(entry);
        var bytes = new byte[entry.Length];
        using var payload = OpenTarPayload(entry, token);
        TarArchiveContent.ReadExactly(payload, bytes, token);
        return new MemoryStream(bytes, writable: false);
    }

    private void CopyTarMember(int ordinal, Stream destination, CancellationToken token) {
        ArchiveInspectionEntry entry = Entries[ordinal];
        ReserveTarRead(entry);
        using var input = OpenTarPayload(entry, token);
        Copy(input, destination, token);
        if (input.Position != entry.Length) throw new InvalidDataException("Archive member ended before its declared size.");
    }

    // Reader can skip unselected TAR payloads, but must admit its selected set before publishing any chunks.
    internal void ReserveTarSelection(IEnumerable<ArchiveInspectionEntry> entries, CancellationToken token) {
        lock (_gate) {
            ThrowIfDisposed();
            if (_tar == null) return;
            if (_reservedTarOrdinals != null) throw new InvalidOperationException("A TAR selection is already reserved.");
            var ordinals = new HashSet<int>();
            long selected = 0, expanded = 0;
            foreach (ArchiveInspectionEntry entry in entries) {
                token.ThrowIfCancellationRequested();
                if (!entry.CanRead || !ordinals.Add(entry.Ordinal)) continue;
                _limits.CheckEntry(entry.Length);
                ArchiveLimits.Add(ref selected, entry.Length, _limits.Expanded - _readBytes, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
                expanded += TarReadExpansion(entry);
            }
            ArchiveLimits.Check(selected, _limits.DecompressionWork.MaximumBytes - _tarWorkBytes,
                nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes));
            token.ThrowIfCancellationRequested();
            _limits.Operation.ReserveRead(selected, expanded, selected);
            _readBytes += selected;
            _tarWorkBytes += selected;
            _reservedTarOrdinals = ordinals;
        }
    }

    private void ReserveTarRead(ArchiveInspectionEntry entry) {
        _limits.CheckEntry(entry.Length);
        ArchiveLimits.Check(entry.Length, _limits.Expanded - _readBytes, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
        ArchiveLimits.Check(entry.Length, _limits.DecompressionWork.MaximumBytes - _tarWorkBytes,
            nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.ReserveRead(entry.Length, TarReadExpansion(entry), entry.Length);
        _readBytes += entry.Length;
        _tarWorkBytes += entry.Length;
    }

    private ArchiveReadBatch ReadIndependentBatch(IReadOnlyList<int> ordinals, long maximum, CancellationToken token) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        ArchiveReadPlan plan = PlanRead(ordinals, token);
        ArchiveLimits.Check(plan.SelectedBytes, maximum, "maxSelectedBytes");
        ArchiveLimits.Check(plan.SelectedBytes, _limits.Expanded - _readBytes, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
        ArchiveLimits.Check(plan.DecompressionWorkBytes, _limits.DecompressionWork.MaximumBytes - (_rarLegacy?.Work ?? _package?.Work ?? _tarWorkBytes),
            nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes));
        _limits.Operation.CheckRead(plan.SelectedBytes, plan.DecodedBytes, plan.DecompressionWorkBytes);

        var members = new List<ArchiveReadMember>(plan.Entries.Count);
        long legacyWorkBefore = _rarLegacy?.Work ?? 0;
        try {
            foreach (ArchiveInspectionEntry entry in plan.Entries) {
                token.ThrowIfCancellationRequested();
                members.Add(new ArchiveReadMember(entry, OpenRead(entry.Ordinal, token)));
            }
            token.ThrowIfCancellationRequested();
            long work = _rarLegacy is { } legacy ? legacy.Work - legacyWorkBefore : plan.DecompressionWorkBytes;
            return new ArchiveReadBatch(members, plan.SelectedBytes, plan.DecodedBytes, work);
        } catch {
            foreach (ArchiveReadMember member in members) member.Content.Dispose();
            throw;
        }
    }
}
