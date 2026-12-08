using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public static partial class ArchiveInspector {
    /// <summary>Snapshots one ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set and lists its members. The format is
    /// detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance. Only the supplied paths are opened, except that a single <c>.7z.001</c> path also
    /// opens its consecutively numbered siblings. All source handles close before the inspection is returned.</summary>
    /// <exception cref="NotSupportedException">The first volume is not a supported multi-volume container.</exception>
    public static ArchiveInspection OpenVolumes(IReadOnlyList<string> volumePaths,
        ArchiveInspectionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumePaths);
            if (volumePaths.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumePaths));
            return ArchiveVolumes.Detect(volumePaths, options?.MaxSevenZipPrefixBytes ?? 0, options?.MaxZipPrefixBytes ?? 0,
                cancellationToken) switch {
                ArchiveFormatKind.Zip => OpenZipVolumes(volumePaths, options, cancellationToken),
                ArchiveFormatKind.SevenZip when IsNumberedSevenZipStart(volumePaths) => OpenSevenZipVolumes(volumePaths[0], options, cancellationToken),
                ArchiveFormatKind.SevenZip => OpenSevenZipVolumePaths(volumePaths, options, cancellationToken),
                ArchiveFormatKind.Cab => OpenCabinetVolumePaths(volumePaths, options, cancellationToken),
                ArchiveFormatKind.RarLegacy => OpenLegacyVolumePaths(volumePaths, options, cancellationToken),
                _ => OpenRar5Volumes(volumePaths, options, cancellationToken)
            };
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Snapshots one ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set from caller-owned streams. The format is
    /// detected from the first volume, or from a signature within <see cref="ArchiveInspectionOptions.MaxSevenZipPrefixBytes"/>
    /// or <see cref="ArchiveInspectionOptions.MaxZipPrefixBytes"/> when those allow a prefix. Seekable streams are read from
    /// their beginning and their positions restored on success or failure; nonseekable streams are consumed from their
    /// current positions. All streams remain open.</summary>
    /// <exception cref="NotSupportedException">The first volume is not a supported multi-volume container.</exception>
    public static ArchiveInspection OpenVolumes(IReadOnlyList<Stream> volumes,
        ArchiveInspectionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumes);
            if (volumes.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumes));
            long[] positions = ArchiveVolumes.Rewind(volumes);
            try {
                IReadOnlyList<Stream> ordered = volumes;
                ArchiveFormatKind format = ArchiveVolumes.Detect(ref ordered, options?.MaxSevenZipPrefixBytes ?? 0,
                    options?.MaxZipPrefixBytes ?? 0, options?.MaxInputBytes ?? long.MaxValue, cancellationToken);
                return format switch {
                    ArchiveFormatKind.Zip => OpenZipVolumes(ordered, options, cancellationToken),
                    ArchiveFormatKind.SevenZip => OpenSevenZipVolumes(ordered, options, cancellationToken),
                    ArchiveFormatKind.Cab => OpenCabinetVolumes(ordered, options, cancellationToken),
                    ArchiveFormatKind.RarLegacy => OpenRarLegacyVolumes(ordered, options, cancellationToken),
                    _ => OpenRar5Volumes(ordered, options, cancellationToken)
                };
            } finally { ArchiveVolumes.Restore(volumes, positions); }
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    internal static bool IsNumberedSevenZipStart(IReadOnlyList<string> paths) =>
        paths.Count == 1 && paths[0].EndsWith(".7z.001", StringComparison.OrdinalIgnoreCase);

    private static ArchiveInspection OpenSevenZipVolumePaths(IReadOnlyList<string> paths,
        ArchiveInspectionOptions? options, CancellationToken token) {
        using Stream source = SevenZipVolumeStream.Open(paths, token);
        return Open(source, options, token, null, ArchiveFormatKind.SevenZip);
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
