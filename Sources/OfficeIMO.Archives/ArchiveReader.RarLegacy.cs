using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    private static void ThrowIfRarLegacyStructureInvalid(ArchiveEntry entry) {
        if (entry.Diagnostic is { Code: RarLegacyArchive.StructuralDiagnostic } issue)
            throw ArchiveCorruption.Create(issue.Message);
    }

    private RarLegacyVolumeSources? _rarLegacySnapshots;
    private RarLegacyArchive? _rarLegacy;
    // Kept apart from the archive, so the comment stays readable after Dispose like the rest of the listing.
    private string? _rarLegacyComment;

    internal bool HasRarGroupedReads => _rar5 != null || _rarLegacy?.HasSolidGroups == true;

    internal int RarReadGroup(int ordinal) => _rar5?.ReadGroup(ordinal) ?? _rarLegacy?.ReadGroup(ordinal) ?? ordinal;

    internal int? RarLegacySolidGroup(int ordinal) {
        int group = _rarLegacy?.Members[ordinal].SolidGroupOrdinal ?? -1;
        return group < 0 ? null : group;
    }

    internal ArchiveReader(RarLegacyVolumeSources snapshots, ArchiveLimits limits, int directoryRecords, CancellationToken token) {
        _limits = limits;
        _directoryRecords = directoryRecords;
        _rarLegacySnapshots = snapshots;
        InputLength = snapshots.Length;
        VolumeCount = snapshots.Volumes.Count;
        Kind = ArchiveFormatKind.RarLegacy;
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

    private IReadOnlyList<ArchiveEntry> ReadRarLegacyInventory(RarLegacyArchive archive, CancellationToken token) {
        _rarLegacyComment = archive.Comment;
        var entries = new List<ArchiveEntry>(archive.Members.Count);
        foreach (var member in archive.Members) {
            token.ThrowIfCancellationRequested();
            ArchiveInspectionDiagnostic? diagnostic = member.IsDirectory
                ? new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "This legacy RAR directory has no regular file payload.")
                : member.StructuralIssue is { } problem ? new ArchiveInspectionDiagnostic(RarLegacyArchive.StructuralDiagnostic, problem)
                : member.Identity is { IsEncrypted: true, UsesAes: false } ? new ArchiveInspectionDiagnostic(RarLegacyArchive.EncryptionDiagnostic,
                    "The legacy RAR member uses a cipher older than AES, which is unsupported.")
                : member.CanRead && archive.NeedsPassword(member) ? new ArchiveInspectionDiagnostic(RarLegacyArchive.PasswordRequired, RarLegacyArchive.CredentialMessage)
                : member.CanRead ? null
                : member.Method != RarLegacyArchive.Stored
                    ? new ArchiveInspectionDiagnostic(RarLegacyArchive.CompressionDiagnostic, member.UnsupportedReason ?? $"Legacy RAR method 0x{member.Method:x2} is unsupported.")
                    : new ArchiveInspectionDiagnostic("RAR_LEGACY_STORED_VERSION", "The legacy RAR stored-member version is unsupported.");
            ArchiveCompression compression = member.Method == RarLegacyArchive.Stored ? ArchiveCompression.Stored
                : member.CanRead ? ArchiveCompression.RarLegacy : ArchiveCompression.Unknown;
            string? linkTarget = null;
            if (member.Kind == ArchiveEntryKind.SymbolicLink && diagnostic == null) {
                diagnostic = new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "This legacy RAR symbolic link has no regular file payload.");
                try {
                    linkTarget = archive.ReadListedLinkTarget(member.Ordinal, token);
                } catch (OfficePasswordException error) {
                    diagnostic = new ArchiveInspectionDiagnostic(RarLegacyArchive.PasswordRejected, error.Message);
                } catch (OfficeInvalidFileException error) {
                    diagnostic = new ArchiveInspectionDiagnostic(RarLegacyArchive.StructuralDiagnostic, error.Message);
                } catch (NotSupportedException error) {
                    diagnostic = new ArchiveInspectionDiagnostic(RarLegacyArchive.CompressionDiagnostic, error.Message);
                }
            }
            entries.Add(new ArchiveEntry(entries.Count, member.Name, null, member.RelativePath, member.Length,
                null, null, null, compression,
                member.Method, null, null, null, null, null, diagnostic, compressedLength: member.PackedLength,
                kind: member.Kind, linkTarget: linkTarget) {
                LinkKind = member.Kind == ArchiveEntryKind.SymbolicLink ? ArchiveLinkKind.SymbolicLink : null
            });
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

    private void CopyRarLegacySelection(RarLegacyArchive.ReadSelection selection, Action<int, Action<Stream>> writeSelected,
        CancellationToken token, bool skipUnsupportedProfiles = false) {
        RarLegacyArchive archive = _rarLegacy!;
        long before = archive.Expanded;
        try {
            archive.CopySelectedPayloads(selection, writeSelected, token, skipUnsupportedProfiles);
        } finally {
            _readBytes += archive.Expanded - before;
        }
    }

    private ArchiveReadBatch ReadRarLegacySolidBatch(IReadOnlyList<int> ordinals, long maximum, CancellationToken token) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        ArchiveReadPlan plan = PlanRead(ordinals, token, out _, out RarLegacyArchive.ReadSelection? selection);
        ArchiveLimits.Check(plan.SelectedBytes, maximum, "maxSelectedBytes");
        RarLegacyArchive archive = _rarLegacy!;
        long before = archive.Expanded, workBefore = archive.Work;
        var members = new List<ArchiveReadMember>(ordinals.Count);
        try {
            var payloads = archive.ReadSelectedPayloads(selection!, token);
            foreach (ArchiveEntry entry in plan.Entries) {
                token.ThrowIfCancellationRequested();
                members.Add(new ArchiveReadMember(entry, new MemoryStream(payloads[entry.Ordinal], writable: false)));
            }
            token.ThrowIfCancellationRequested();
            return new ArchiveReadBatch(members, plan.SelectedBytes, archive.Expanded - before, archive.Work - workBefore);
        } catch {
            foreach (ArchiveReadMember member in members) member.Content.Dispose();
            throw;
        } finally {
            _readBytes += archive.Expanded - before;
        }
    }

    internal void ReadRarLegacyMembersForIngestion(IReadOnlyList<int> ordinals, Action<int, byte[]> consume, CancellationToken token) {
        lock (_gate) {
            PlanRead(ordinals, token, out _, out RarLegacyArchive.ReadSelection? selection);
            RarLegacyArchive archive = _rarLegacy!;
            long before = archive.Expanded;
            try {
                archive.ReadSelectedPayloads(selection!, consume, token);
            } finally {
                _readBytes += archive.Expanded - before;
            }
        }
    }
}
