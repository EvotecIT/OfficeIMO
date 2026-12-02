namespace OfficeIMO.Archives;

public static partial class ArchiveReader {
    /// <summary>Reads selected files from explicitly ordered ZIP volumes. Each input is consumed from its
    /// current position to EOF and left open. The selected payloads are independently verified before return.</summary>
    public static IReadOnlyList<ArchiveEntryData> ReadZipVolumes(IReadOnlyList<Stream> orderedVolumes,
        ArchiveReadOptions? options = null, CancellationToken cancellationToken = default) {
        ArchiveLimits limits = (options ?? new ArchiveReadOptions()).Limits();
        var (source, starts) = ZipVolumeSnapshots.Create(orderedVolumes, limits, cancellationToken);
        using (source)
            return Read(source, limits, cancellationToken, inputAdmitted: true, volumeStarts: starts);
    }

    /// <summary>Reads and verifies selected files from ZIP volumes in the supplied path order.</summary>
    public static IReadOnlyList<ArchiveEntryData> ReadZipVolumes(IReadOnlyList<string> orderedPaths,
        ArchiveReadOptions? options = null, CancellationToken cancellationToken = default) {
        ArchiveLimits limits = (options ?? new ArchiveReadOptions()).Limits();
        var (source, starts) = ZipVolumeSnapshots.Create(orderedPaths, limits, cancellationToken);
        using (source)
            return Read(source, limits, cancellationToken, inputAdmitted: true, volumeStarts: starts);
    }
}
