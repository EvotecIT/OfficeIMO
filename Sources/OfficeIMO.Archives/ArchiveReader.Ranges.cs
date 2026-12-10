namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    private ArchiveSnapshotLease? _lease;

    /// <summary>Opens a stored member in place when nothing has to be decoded or verified first: ar, ISO 9660 and cpio
    /// members without a byte-sum checksum, and non-sparse members of an uncompressed TAR. Returns null otherwise.
    /// The member is charged like any read, but its size is bounded only by <see cref="ArchiveReaderOptions.MaxEntryBytes"/>,
    /// not by memory or temporary storage.</summary>
    private Stream? OpenStoredRange(int ordinal, CancellationToken token) {
        ArchiveEntry entry = Entries[ordinal];
        if (entry.Kind != ArchiveEntryKind.File || _snapshot == null) return null;
        IReadOnlyList<(long Offset, long Length)> extents;
        if (_package != null) {
            if (_package.HasChecksum(ordinal)) return null;
            extents = _package.Extents(ordinal);
            ReservePackageMember(ordinal, token);
        } else if (_tar is { Compressed: false, IsTar: true } && _tarMembers is { } members && !members[ordinal].IsSparse) {
            extents = new[] { (members[ordinal].DataOffset, entry.Length) };
            if (_reservedTarOrdinals?.Remove(ordinal) != true) ReserveTarRead(entry);
        } else {
            return null;
        }
        _lease ??= new ArchiveSnapshotLease(_snapshot, _gate);
        return new ArchiveRangeStream(_lease, extents, entry.Length);
    }
}
