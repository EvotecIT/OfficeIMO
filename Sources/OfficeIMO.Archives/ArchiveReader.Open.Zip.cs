namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Inventories explicitly ordered ZIP parts. Seekable inputs are read from their beginning
    /// and their original positions are restored. Nonseekable inputs are consumed to EOF. All remain open.</summary>
    internal static ArchiveReader OpenZipVolumes(IReadOnlyList<Stream> orderedVolumes, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(options);
        var (source, starts) = ZipVolumeSnapshots.Create(orderedVolumes, limits, cancellationToken, restorePositions: true);
        return new ArchiveReader(source, limits, options.MaxDirectoryRecords, cancellationToken, zipVolumeStarts: starts);
    }

    /// <summary>Inventories ZIP volumes from the given paths in order. All source handles close before the session is returned.</summary>
    internal static ArchiveReader OpenZipVolumes(IReadOnlyList<string> orderedPaths, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(options);
        var (source, starts) = ZipVolumeSnapshots.Create(orderedPaths, limits, cancellationToken);
        return new ArchiveReader(source, limits, options.MaxDirectoryRecords, cancellationToken, zipVolumeStarts: starts);
    }
}
