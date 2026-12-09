using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Snapshots one ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set and lists its members. The format is
    /// detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance. Only the supplied paths are opened, except that a single <c>.7z.001</c> path also
    /// opens its consecutively numbered siblings. A single path that is not a <c>.7z.001</c> volume is opened as one archive of
    /// any supported format. All source handles close before the reader is returned.</summary>
    /// <exception cref="NotSupportedException">The first volume is not a supported multi-volume container.</exception>
    public static ArchiveReader Open(IReadOnlyList<string> volumePaths,
        ArchiveReaderOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumePaths);
            if (volumePaths.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumePaths));
            if (volumePaths.Count == 1 && !IsNumberedSevenZipStart(volumePaths)) return OpenSingleVolume(volumePaths[0], options, cancellationToken);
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
    /// detected from the first volume, or from a signature within <see cref="ArchiveReaderOptions.MaxSevenZipPrefixBytes"/>
    /// or <see cref="ArchiveReaderOptions.MaxZipPrefixBytes"/> when those allow a prefix. Seekable streams are read from
    /// their beginning and their positions restored on success or failure; nonseekable streams are consumed from their
    /// current positions. A single stream is opened as one archive of any supported format. All streams remain open.</summary>
    /// <exception cref="NotSupportedException">The first volume is not a supported multi-volume container.</exception>
    public static ArchiveReader Open(IReadOnlyList<Stream> volumes,
        ArchiveReaderOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumes);
            if (volumes.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumes));
            if (volumes.Count == 1) return Open(volumes[0], options, cancellationToken);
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

    /// <summary>Opens one path given as an ordered volume set. Without a source name the format comes from the file's
    /// signature first, and its name only selects formats that have none, such as Brotli.</summary>
    private static ArchiveReader OpenSingleVolume(string path, ArchiveReaderOptions? options, CancellationToken token) {
        if (options?.SourceName != null) return Open(path, options, token);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        ArchiveFormatKind? format = ArchiveExtractor.DetectSignature(source, token,
            options?.MaxSevenZipPrefixBytes ?? 0, options?.MaxZipPrefixBytes ?? 0);
        return Open(source, options, token, Path.GetFileName(path), format);
    }

    internal static bool IsNumberedSevenZipStart(IReadOnlyList<string> paths) =>
        paths.Count == 1 && paths[0].EndsWith(".7z.001", StringComparison.OrdinalIgnoreCase);

    private static ArchiveReader OpenSevenZipVolumePaths(IReadOnlyList<string> paths,
        ArchiveReaderOptions? options, CancellationToken token) {
        using Stream source = SevenZipVolumeStream.Open(paths, token);
        return Open(source, options, token, null, ArchiveFormatKind.SevenZip);
    }

    private static ArchiveReader OpenCabinetVolumePaths(IReadOnlyList<string> paths,
        ArchiveReaderOptions? options, CancellationToken token) {
        var requested = options ?? new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(requested);
        byte[][] parts = CabinetVolumeSources.Snapshot(paths, limits, token, out long length);
        return new ArchiveReader(parts, length, limits, requested.MaxDirectoryRecords, token);
    }

    private static ArchiveReader OpenLegacyVolumePaths(IReadOnlyList<string> paths,
        ArchiveReaderOptions? options, CancellationToken token) {
        var requested = options ?? new ArchiveReaderOptions();
        ArchiveLimits limits = CreateLimits(requested);
        return new ArchiveReader(RarLegacyVolumeSources.SnapshotPaths(paths, limits, token),
            limits, requested.MaxDirectoryRecords, token);
    }
}
