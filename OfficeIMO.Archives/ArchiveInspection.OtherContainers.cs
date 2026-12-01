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
                    ? new ArchiveInspectionDiagnostic("7Z_COMPRESSION", "The 7z folder uses unsupported compression.") : null;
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
                byte[] decoded = group.Key is int folder ? DecodeSevenZipFolder(folder, token) : Array.Empty<byte>();
                foreach (var item in group) {
                    token.ThrowIfCancellationRequested();
                    members[item.Result] = new ArchiveReadMember(item.Entry, SevenZipPayload(item.Entry, decoded));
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
        byte[] decoded = entry.FolderOrdinal is int folder ? DecodeSevenZipFolder(folder, token) : Array.Empty<byte>();
        return SevenZipPayload(entry, decoded);
    }

    private byte[] DecodeSevenZipFolder(int folder, CancellationToken token) {
        long before = _sevenZip!.Expanded;
        try {
            return _sevenZip.DecodeFolder(folder, _limits.Expanded - _readBytes, token);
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
        _limits.Operation.CheckRead(selectedBytes, block.Size, block.MinimumWork);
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
