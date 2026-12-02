using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public static partial class ArchiveInspector {
    /// <summary>Snapshots one explicitly ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set.
    /// Only the supplied paths are opened. The returned inventory owns its snapshots.</summary>
    public static ArchiveInspection OpenVolumes(ArchiveFormat format, IReadOnlyList<string> volumePaths,
        ArchiveInspectionOptions? options = null, CancellationToken cancellationToken = default) =>
        format switch {
            ArchiveFormat.Zip => OpenZipVolumes(volumePaths, options, cancellationToken),
            ArchiveFormat.SevenZip => OpenSevenZipVolumePaths(volumePaths, options, cancellationToken),
            ArchiveFormat.Cab => OpenCabinetVolumePaths(volumePaths, options, cancellationToken),
            ArchiveFormat.RarLegacy => OpenLegacyVolumePaths(volumePaths, options, cancellationToken),
            ArchiveFormat.Rar5 => OpenRar5Volumes(volumePaths, options, cancellationToken),
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "This archive format does not accept an ordered volume set.")
        };

    private static ArchiveInspection OpenSevenZipVolumePaths(IReadOnlyList<string> paths,
        ArchiveInspectionOptions? options, CancellationToken token) {
        using Stream source = SevenZipVolumeStream.Open(paths, token);
        return Open(source, options, token, null, ArchiveFormat.SevenZip);
    }

    private static ArchiveInspection OpenCabinetVolumePaths(IReadOnlyList<string> paths,
        ArchiveInspectionOptions? options, CancellationToken token) {
        var requested = options ?? new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(requested);
        byte[][] parts = CabinetVolumeSources.Snapshot(paths, limits, token, out long length);
        return new ArchiveInspection(parts, length, limits, requested.MaxDirectoryRecords, token);
    }

    private static ArchiveInspection OpenLegacyVolumePaths(IReadOnlyList<string> paths,
        ArchiveInspectionOptions? options, CancellationToken token) {
        var requested = options ?? new ArchiveInspectionOptions();
        ArchiveLimits limits = CreateLimits(requested);
        return new ArchiveInspection(RarLegacyVolumeSources.SnapshotPaths(paths, limits, token),
            limits, requested.MaxDirectoryRecords, token);
    }
}
