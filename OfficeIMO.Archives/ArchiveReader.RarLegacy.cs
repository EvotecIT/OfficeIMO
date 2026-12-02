using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

public static partial class ArchiveReader {
    /// <summary>Reads selected stored files from an ordinary legacy RAR archive. The source is consumed from its
    /// current position through EOF and left open.</summary>
    public static IReadOnlyList<ArchiveEntryData> ReadRarLegacy(Stream source, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        return ReadRarLegacyVolumes(new[] { source }, options, cancellationToken);
    }

    /// <summary>Reads selected stored files from a complete, explicitly ordered legacy RAR set. Each caller-owned
    /// volume is consumed from its current position through EOF and left open. Results follow authored order.</summary>
    public static IReadOnlyList<ArchiveEntryData> ReadRarLegacyVolumes(IReadOnlyList<Stream> volumes,
        ArchiveReadOptions? options = null, CancellationToken cancellationToken = default) {
        var limits = (options ?? new ArchiveReadOptions()).Limits();
        using var snapshots = RarLegacyVolumeSources.Snapshot(volumes, limits, cancellationToken);
        var archive = RarLegacyArchive.Open(snapshots.Volumes, limits, cancellationToken);
        return ReadRarLegacy(archive, limits, cancellationToken);
    }

    private static IReadOnlyList<ArchiveEntryData> ReadRarLegacy(RarLegacyArchive archive, ArchiveLimits limits,
        CancellationToken cancellationToken) {
        var results = new List<ArchiveEntryData>();
        var selection = SelectRarLegacy(archive, limits, cancellationToken);
        foreach (int ordinal in selection)
            results.Add(new ArchiveEntryData(archive.Members[ordinal].RelativePath, archive.ReadMember(ordinal, cancellationToken)));
        cancellationToken.ThrowIfCancellationRequested();
        return results.AsReadOnly();
    }

    internal static List<int> SelectRarLegacy(RarLegacyArchive archive, ArchiveLimits limits, CancellationToken token) {
        var selection = new List<int>();
        long total = 0;
        for (int ordinal = 0; ordinal < archive.Members.Count; ordinal++) {
            token.ThrowIfCancellationRequested();
            var member = archive.Members[ordinal];
            if (member.IsDirectory || !limits.Select(member.RelativePath)) continue;
            if (!member.CanRead)
                throw new NotSupportedException($"The legacy RAR method or unpack version is unsupported for member '{member.Name}'.");
            ArchiveLimits.Add(ref total, member.Length, limits.Expanded, nameof(ArchiveReadOptions.MaxExpandedBytes));
            selection.Add(ordinal);
        }
        return selection;
    }
}
