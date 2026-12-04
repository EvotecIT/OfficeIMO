using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    private static IReadOnlyList<ArchiveInspectionEntry> ReadSevenZipInventory(SevenZipArchive archive, CancellationToken token) {
        var entries = new List<ArchiveInspectionEntry>();
        foreach (SevenZipArchiveEntry member in archive.List()) {
            token.ThrowIfCancellationRequested();
            var folder = member.FolderOrdinal is int ordinal ? archive.Folder(ordinal) : null;
            var diagnostic = member.Kind is not (ArchiveEntryKind.File or ArchiveEntryKind.Directory)
                ? new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "This 7z member has no regular file payload.")
                : member.Compression == ArchiveCompression.Unknown
                    ? new ArchiveInspectionDiagnostic("7Z_COMPRESSION", "The 7z folder uses unsupported compression.")
                    : folder?.IsEncrypted == true && !archive.HasPassword
                        ? new ArchiveInspectionDiagnostic(SevenZipAes.PasswordRequired, "The 7z member is encrypted. Supply SevenZipPassword to read it.")
                        : null;
            entries.Add(new ArchiveInspectionEntry(member.Ordinal, member.Name, null, member.RelativePath, member.Length,
                null, null, null, member.Compression, null, member.FolderOrdinal, folder?.PackedSize, folder?.Size,
                null, null, diagnostic, lastWriteTime: member.LastWriteTime, kind: member.Kind, unixMode: member.UnixMode));
        }
        return entries.AsReadOnly();
    }

    private ArchiveReadBatch ReadSevenZipBatch(IReadOnlyList<int> ordinals, long maximum, CancellationToken token) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        ArchiveReadPlan plan = PlanRead(ordinals, token);
        ArchiveLimits.Check(plan.SelectedBytes, maximum, "maxSelectedBytes");
        ArchiveLimits.Check(plan.DecodedBytes, _limits.Expanded - _readBytes, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
        _limits.Operation.CheckRead(plan.SelectedBytes, plan.DecodedBytes, plan.DecompressionWorkBytes);
        _limits.Operation.Select(plan.SelectedBytes);
        long before = _sevenZip!.Work;
        long decodedBefore = _sevenZip.Expanded;
        var members = new ArchiveReadMember?[plan.Entries.Count];
        try {
            var groups = plan.Entries.Select((entry, result) => (Entry: entry, Result: result))
                .GroupBy(item => item.Entry.FolderOrdinal);
            foreach (var group in groups) {
                token.ThrowIfCancellationRequested();
                byte[] decoded = group.Key is int folder
                    ? DecodeSevenZipFolder(folder, token, group.First().Entry.RawName) : Array.Empty<byte>();
                try {
                    foreach (var item in group) {
                        token.ThrowIfCancellationRequested();
                        members[item.Result] = new ArchiveReadMember(item.Entry, SevenZipPayload(item.Entry, decoded));
                    }
                } finally {
                    if (group.Key is int decodedFolder && _sevenZip.Folder(decodedFolder).IsEncrypted)
                        Array.Clear(decoded, 0, decoded.Length);
                }
            }
            token.ThrowIfCancellationRequested();
            return new ArchiveReadBatch(members.Select(member => member!).ToList(), plan.SelectedBytes,
                _sevenZip.Expanded - decodedBefore, _sevenZip.Work - before);
        } catch {
            foreach (var member in members) member?.Content.Dispose();
            throw;
        }
    }

    private Stream OpenSevenZipMember(int ordinal, CancellationToken token) {
        ArchiveInspectionEntry entry = Entries[ordinal];
        _limits.CheckEntry(entry.Length);
        _limits.Operation.Select(entry.Length);
        if (entry.FolderOrdinal is not int folder) return SevenZipPayload(entry, Array.Empty<byte>());
        byte[] decoded = DecodeSevenZipFolder(folder, token, entry.RawName);
        try { return SevenZipPayload(entry, decoded); }
        finally {
            if (_sevenZip!.Folder(folder).IsEncrypted) Array.Clear(decoded, 0, decoded.Length);
        }
    }

    private byte[] DecodeSevenZipFolder(int folder, CancellationToken token, string subject) {
        long before = _sevenZip!.Expanded;
        try {
            return _sevenZip.DecodeFolder(folder, _limits.Expanded - _readBytes, token, subject);
        } finally {
            // The decoder reserves expansion before reading the folder. Charge only attempts that reached that step.
            _readBytes += _sevenZip.Expanded - before;
        }
    }

    private void CopySevenZipMember(ArchiveInspectionEntry entry, long selectedBytes, Stream sink, CancellationToken token) {
        if (entry.FolderOrdinal is not int folder) {
            _limits.Operation.Select(selectedBytes);
            return;
        }

        long remaining = _limits.Expanded - _readBytes;
        var block = _sevenZip!.Folder(folder);
        ArchiveLimits.Check(block.Size, remaining, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
        _limits.Operation.CheckRead(selectedBytes, block.Size, _sevenZip.MinimumReadWork(block));
        _limits.Operation.Select(selectedBytes);
        long before = _sevenZip.Expanded;
        try {
            _sevenZip.CopyVerifiedMemberTo(entry.Ordinal, sink, remaining, token);
        } finally {
            _readBytes += _sevenZip.Expanded - before;
        }
    }

    private Stream SevenZipPayload(ArchiveInspectionEntry entry, byte[] folder) {
        if (entry.Length == 0) return new MemoryStream(Array.Empty<byte>(), writable: false);
        var bytes = new byte[checked((int)entry.Length)];
        Buffer.BlockCopy(folder, _sevenZip!.MemberOffset(entry.Ordinal), bytes, 0, bytes.Length);
        return new MemoryStream(bytes, writable: false);
    }
}
