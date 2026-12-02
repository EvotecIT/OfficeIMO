using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    private static void ThrowIfRarLegacyStructureInvalid(ArchiveInspectionEntry entry) {
        if (entry.Diagnostic is { Code: RarLegacyArchive.StructuralDiagnostic } issue)
            throw new InvalidDataException(issue.Message);
    }

    private RarLegacyVolumeSources? _rarLegacySnapshots;
    private RarLegacyArchive? _rarLegacy;

    internal ArchiveInspection(RarLegacyVolumeSources snapshots, ArchiveLimits limits, int directoryRecords, CancellationToken token) {
        _limits = limits;
        _directoryRecords = directoryRecords;
        _rarLegacySnapshots = snapshots;
        InputLength = snapshots.Length;
        VolumeCount = snapshots.Volumes.Count;
        Format = ArchiveFormat.RarLegacy;
        StorageStreams = Array.Empty<ArchiveStorageStream>();
        try {
            _rarLegacy = RarLegacyArchive.Open(snapshots.Volumes, limits, token, expectedNewNaming: snapshots.NewNaming,
                validatePaths: false);
            Entries = ReadRarLegacyInventory(_rarLegacy, token);
            token.ThrowIfCancellationRequested();
        } catch {
            Dispose();
            throw;
        }
    }

    private static IReadOnlyList<ArchiveInspectionEntry> ReadRarLegacyInventory(RarLegacyArchive archive, CancellationToken token) {
        var entries = new List<ArchiveInspectionEntry>(archive.Members.Count);
        foreach (var member in archive.Members) {
            token.ThrowIfCancellationRequested();
            ArchiveInspectionDiagnostic? diagnostic = member.IsDirectory
                ? new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "This legacy RAR directory has no regular file payload.")
                : member.StructuralIssue is { } problem ? new ArchiveInspectionDiagnostic(RarLegacyArchive.StructuralDiagnostic, problem)
                : member.CanRead ? null
                : member.Method != RarLegacyArchive.Stored
                    ? new ArchiveInspectionDiagnostic(RarLegacyArchive.CompressionDiagnostic, $"Legacy RAR method 0x{member.Method:x2} is unsupported.")
                    : new ArchiveInspectionDiagnostic("RAR_LEGACY_STORED_VERSION", "The legacy RAR stored-member version is unsupported.");
            ArchiveCompression compression = member.Method == RarLegacyArchive.Stored ? ArchiveCompression.Store
                : member.CanRead ? ArchiveCompression.RarLegacy : ArchiveCompression.Unknown;
            entries.Add(new ArchiveInspectionEntry(entries.Count, member.Name, null, member.RelativePath, member.Length,
                null, null, null, compression,
                member.Method, null, null, null, null, null, diagnostic, isDirectory: member.IsDirectory,
                compressedLength: member.PackedLength));
        }
        return entries.AsReadOnly();
    }

    private Stream OpenRarLegacyMember(int ordinal, CancellationToken token) {
        long before = _rarLegacy!.Expanded;
        try {
            return new MemoryStream(_rarLegacy.ReadMember(ordinal, token), writable: false);
        } finally {
            _readBytes += _rarLegacy.Expanded - before;
        }
    }

    private void CopyRarLegacyMember(int ordinal, Stream sink, CancellationToken token) {
        long before = _rarLegacy!.Expanded;
        try {
            _rarLegacy.CopyMember(ordinal, sink, token);
        } finally {
            _readBytes += _rarLegacy.Expanded - before;
        }
    }
}
