namespace OfficeIMO.Archives;

public static partial class ArchiveInspector {
    /// <summary>Inventories explicitly ordered ZIP parts. Seekable inputs are read from their beginning
    /// and their original positions are restored. Nonseekable inputs are consumed to EOF. All remain open.</summary>
    internal static ArchiveInspection OpenZipVolumes(IReadOnlyList<Stream> orderedVolumes, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(options);
        var (source, starts) = ZipVolumeSnapshots.Create(orderedVolumes, limits, cancellationToken, restorePositions: true);
        return new ArchiveInspection(source, limits, options.MaxDirectoryRecords, cancellationToken, zipVolumeStarts: starts);
    }

    /// <summary>Inventories ZIP volumes from the given paths in order. All source handles close before the session is returned.</summary>
    internal static ArchiveInspection OpenZipVolumes(IReadOnlyList<string> orderedPaths, ArchiveInspectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        options ??= new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(options);
        var (source, starts) = ZipVolumeSnapshots.Create(orderedPaths, limits, cancellationToken);
        return new ArchiveInspection(source, limits, options.MaxDirectoryRecords, cancellationToken, zipVolumeStarts: starts);
    }
}
