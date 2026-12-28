using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public static partial class ArchiveRecovery {
    private static ArchiveReader OpenListed(Stream data, ArchiveFormatKind kind, ArchiveExtractionOptions options, ArchiveLimits limits,
        CancellationToken token) {
        try { return ArchiveReader.OpenAdmitted(data, options, limits, kind, token); }
        catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Keeps every member that the archive's own directory lists and that passes verification. Directories and
    /// links are written first, then file content one CAB or 7z folder or RAR solid group at a time, so each group is
    /// decoded once more after verification.</summary>
    private static (string?, long?) RecoverListed(Stream data, ArchiveFormatKind kind, ArchiveExtractionOptions options, ArchiveLimits limits,
        Sink sink, CancellationToken token) {
        using ArchiveReader reader = OpenListed(data, kind, options, limits, token);
        // With a deferred size check the directory can list members over MaxEntryBytes; they are reported rather than
        // verified, so they do not stop the rest.
        var candidates = new List<int>();
        foreach (ArchiveEntry entry in reader.Entries) {
            token.ThrowIfCancellationRequested();
            if (!sink.Select(entry.Path, entry.Kind)) continue;
            if (entry.Kind == ArchiveEntryKind.File && entry.Length > limits.Entry)
                sink.SkippedMembers.Add(new ArchiveSkippedMember(entry.Ordinal, entry.Path, "The member exceeds the entry size limit.",
                    null, null));
            else candidates.Add(entry.Ordinal);
        }
        var verified = new Dictionary<int, ArchiveIntegrityChecks>();
        foreach (ArchiveMemberVerification outcome in reader.Verify(candidates, token).Members) {
            if (outcome.Status == ArchiveVerificationStatus.Verified) verified.Add(outcome.Entry.Ordinal, outcome.IntegrityChecks);
            // A symbolic link has no content to verify; its target was read with the directory.
            else if (outcome.Entry is { Kind: ArchiveEntryKind.SymbolicLink, LinkTarget: not null } && outcome.Code == "ARCHIVE_MEMBER_KIND")
                verified.Add(outcome.Entry.Ordinal, ArchiveIntegrityChecks.Structure);
            else sink.SkippedMembers.Add(new ArchiveSkippedMember(outcome.Entry.Ordinal, outcome.Entry.Path,
                outcome.Message ?? outcome.Status.ToString(), outcome.Code, outcome.ErrorOffset));
        }
        var groups = new Dictionary<(string?, long), List<ArchiveEntry>>();
        var order = new List<List<ArchiveEntry>>();
        foreach (ArchiveEntry entry in reader.Entries) {
            token.ThrowIfCancellationRequested();
            if (!verified.TryGetValue(entry.Ordinal, out ArchiveIntegrityChecks checks)) continue;
            if (entry.Kind == ArchiveEntryKind.File) {
                // A RAR solid chain decodes from its start, so its members are read together.
                var key = (entry.CabinetName, (long?)entry.FolderOrdinal
                    ?? (reader.HasRarGroupedReads ? reader.RarReadGroup(entry.Ordinal) : -1L - entry.Ordinal));
                if (!groups.TryGetValue(key, out var group)) {
                    groups.Add(key, group = new List<ArchiveEntry>());
                    order.Add(group);
                }
                group.Add(entry);
                continue;
            }
            ArchiveWriteEntry? written = entry.Kind switch {
                ArchiveEntryKind.Directory => ArchiveWriteEntry.Directory(entry.Path, entry.LastWriteTime?.ToLocalTime(), Mode(entry)),
                ArchiveEntryKind.SymbolicLink when PortableTarget(entry) is { } target => ArchiveWriteEntry.SymbolicLink(entry.Path, target, entry.LastWriteTime?.ToLocalTime()),
                ArchiveEntryKind.HardLink when entry.LinkTarget != null => ArchiveWriteEntry.HardLink(entry.Path, entry.LinkTarget, entry.LastWriteTime?.ToLocalTime()),
                _ => null
            };
            string? reason = written == null ? "The member's kind or link target cannot be recovered."
                : sink.TryAdd(written, null, 0, checks, charged: false, token);
            if (reason != null) sink.SkippedMembers.Add(new ArchiveSkippedMember(entry.Ordinal, entry.Path, reason, null, null));
        }
        foreach (List<ArchiveEntry> group in order) {
            token.ThrowIfCancellationRequested();
            long selected = 0;
            foreach (ArchiveEntry entry in group) selected = Saturating(selected, entry.Length);
            ArchiveReadBatch batch;
            try {
                batch = reader.ReadMembers(group.Select(entry => entry.Ordinal).ToArray(), Math.Max(selected, 1),
                    ArchiveMemberStorage.TemporaryFile, token);
            } catch (Exception error) when (error is OfficeInvalidFileException or InvalidDataException) {
                foreach (ArchiveEntry entry in group)
                    sink.SkippedMembers.Add(new ArchiveSkippedMember(entry.Ordinal, entry.Path, error.Message, "ARCHIVE_INTEGRITY",
                        (error as OfficeInvalidFileException)?.Offset));
                continue;
            }
            using (batch) {
                foreach (ArchiveReadMember member in batch.Members) {
                    ArchiveEntry entry = member.Entry;
                    Stream content = member.Content;
                    // The batch owns the content stream; the writer disposes only this view of it.
                    // Local time, which is what a ZIP's DOS fields hold.
                    ArchiveWriteEntry written = ArchiveWriteEntry.File(entry.Path,
                        () => new SeekableReadWindowStream(content, 0, content.Length, cancellationToken: token), entry.LastWriteTime?.ToLocalTime(), Mode(entry));
                    string? reason = sink.TryAdd(written, null, entry.Length, verified[entry.Ordinal], charged: false, token);
                    if (reason != null) sink.SkippedMembers.Add(new ArchiveSkippedMember(entry.Ordinal, entry.Path, reason, null, null));
                }
            }
        }
        return (null, null);
    }

    /// <summary>The target as a ZIP stores it, or null for a Windows link to an absolute path, which has no portable form.</summary>
    private static string? PortableTarget(ArchiveEntry entry) {
        if (entry.LinkKind is not (ArchiveLinkKind.WindowsSymbolicLink or ArchiveLinkKind.WindowsJunction)) return entry.LinkTarget;
        string? target = entry.LinkTarget?.Replace('\\', '/');
        return target == null || target.StartsWith("/", StringComparison.Ordinal) || target.IndexOf(':') >= 0 ? null : target;
    }

    private static int? Mode(ArchiveEntry entry) => entry.UnixMode is { } mode ? mode & 0xfff : null;
}
