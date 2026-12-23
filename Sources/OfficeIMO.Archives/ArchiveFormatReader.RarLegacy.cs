using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

internal static partial class ArchiveFormatReader {
    /// <summary>Reads selected stored or supported compressed files from a standalone legacy RAR archive.
    /// The source is consumed from its current position through EOF and left open.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadRarLegacy(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        return ReadRarLegacyVolumes(new[] { source }, options, cancellationToken);
    }

    /// <summary>Reads selected supported files from a complete, explicitly ordered legacy RAR set. Each caller-owned
    /// volume is consumed from its current position through EOF and left open. Results follow authored order.</summary>
    public static IReadOnlyList<ArchiveMemberData> ReadRarLegacyVolumes(IReadOnlyList<Stream> volumes,
        ArchiveMemberReadOptions? options = null, CancellationToken cancellationToken = default) {
        var limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using var snapshots = RarLegacyVolumeSources.Snapshot(volumes, limits, cancellationToken);
        using var archive = RarLegacyArchive.Open(snapshots.Volumes, limits, cancellationToken);
        return ReadRarLegacy(archive, limits, cancellationToken);
    }

    private static IReadOnlyList<ArchiveMemberData> ReadRarLegacy(RarLegacyArchive archive, ArchiveLimits limits,
        CancellationToken cancellationToken) {
        var results = new List<ArchiveMemberData>();
        var selection = SelectRarLegacy(archive, limits, out _, links: false, cancellationToken);
        var groupedPayloads = archive.HasSolidGroups
            ? archive.ReadSelectedPayloads(archive.PlanSelection(selection, cancellationToken), cancellationToken)
            : null;
        foreach (int ordinal in selection) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] data = groupedPayloads == null ? archive.ReadMember(ordinal, cancellationToken) : groupedPayloads[ordinal];
            results.Add(new ArchiveMemberData(archive.Members[ordinal].RelativePath, data));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return results.AsReadOnly();
    }

    /// <summary>Selects the files, and with <paramref name="links"/> also the symbolic links, whose content is their target.</summary>
    internal static List<int> SelectRarLegacy(RarLegacyArchive archive, ArchiveLimits limits, out string?[] targets, bool links,
        CancellationToken token) {
        targets = ArchivePaths.Select(limits, archive.Members.Count, ordinal => (archive.Members[ordinal].Name,
            archive.Members[ordinal].RelativePath, archive.Members[ordinal].Kind), token);
        var selection = new List<int>();
        long total = 0;
        for (int ordinal = 0; ordinal < archive.Members.Count; ordinal++) {
            token.ThrowIfCancellationRequested();
            var member = archive.Members[ordinal];
            if (member.IsDirectory || targets[ordinal] == null) continue;
            if (member.Kind == ArchiveEntryKind.SymbolicLink && !links) continue;
            archive.EnsureReadable(member);
            ArchiveLimits.Add(ref total, member.Length, limits.Expanded, nameof(ArchiveMemberReadOptions.MaxExpandedBytes));
            selection.Add(ordinal);
        }
        return selection;
    }
}
