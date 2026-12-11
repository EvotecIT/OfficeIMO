using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Snapshots one ordered volume set and lists its members. ZIP (split or spanned), 7z, CAB, legacy RAR and
    /// RAR5 sets are detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance.
    /// Any other set is read as byte slices of one archive of any supported format. Only the supplied paths are opened,
    /// except that a single <c>.001</c> path also opens its consecutively numbered siblings. A single other path is opened
    /// as one archive. All source handles close before the reader is returned.</summary>
    /// <exception cref="NotSupportedException">The joined volumes are not a supported format.</exception>
    public static ArchiveReader Open(IReadOnlyList<string> volumePaths,
        ArchiveReaderOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumePaths);
            if (volumePaths.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumePaths));
            if (volumePaths.Count == 1) {
                if (!ArchiveVolumeStream.IsNumberedStart(volumePaths[0])) return OpenSingleVolume(volumePaths[0], options, cancellationToken);
                using Stream numbered = ArchiveVolumeStream.Open(volumePaths[0], cancellationToken);
                return Open(numbered, options, cancellationToken, options?.SourceName ?? ArchiveVolumeStream.NumberedSourceName(volumePaths[0]), null);
            }
            return ArchiveVolumes.Detect(volumePaths, options?.MaxSevenZipPrefixBytes ?? 0, options?.MaxZipPrefixBytes ?? 0,
                cancellationToken) switch {
                ArchiveFormatKind.Zip => OpenZipVolumes(volumePaths, options, cancellationToken),
                ArchiveFormatKind.SevenZip => OpenSlices(volumePaths, options, cancellationToken, ArchiveFormatKind.SevenZip),
                ArchiveFormatKind.Cab => OpenCabinetVolumePaths(volumePaths, options, cancellationToken),
                ArchiveFormatKind.RarLegacy => OpenLegacyVolumePaths(volumePaths, options, cancellationToken),
                ArchiveFormatKind.Rar5 => OpenRar5Volumes(volumePaths, options, cancellationToken),
                _ => OpenSlices(volumePaths, options, cancellationToken, null)
            };
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Snapshots one ordered volume set from caller-owned streams. ZIP, 7z, CAB, legacy RAR and RAR5 sets are
    /// detected from the first volume, or from a signature within <see cref="ArchiveReaderOptions.MaxSevenZipPrefixBytes"/>
    /// or <see cref="ArchiveReaderOptions.MaxZipPrefixBytes"/> when those allow a prefix; any other set is read as byte
    /// slices of one archive. Seekable streams are read from their beginning and their positions restored on success or
    /// failure; nonseekable streams are consumed from their current positions. A single stream is opened as one archive of
    /// any supported format. All streams remain open.</summary>
    /// <exception cref="NotSupportedException">The joined volumes are not a supported format.</exception>
    public static ArchiveReader Open(IReadOnlyList<Stream> volumes,
        ArchiveReaderOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumes);
            if (volumes.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumes));
            if (volumes.Count == 1) return Open(volumes[0], options, cancellationToken);
            long[] positions = ArchiveVolumes.Rewind(volumes);
            try {
                IReadOnlyList<Stream> ordered = volumes;
                ArchiveFormatKind? format = ArchiveVolumes.Detect(ref ordered, options?.MaxSevenZipPrefixBytes ?? 0,
                    options?.MaxZipPrefixBytes ?? 0, options?.MaxInputBytes ?? long.MaxValue, cancellationToken);
                if (format is ArchiveFormatKind.Zip) return OpenZipVolumes(ordered, options, cancellationToken);
                if (format is ArchiveFormatKind.Cab) return OpenCabinetVolumes(ordered, options, cancellationToken);
                if (format is ArchiveFormatKind.RarLegacy) return OpenRarLegacyVolumes(ordered, options, cancellationToken);
                if (format is ArchiveFormatKind.Rar5) return OpenRar5Volumes(ordered, options, cancellationToken);
                using Stream joined = ArchiveVolumeStream.Open(ordered, cancellationToken);
                return Open(joined, options, cancellationToken, options?.SourceName, format);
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

    /// <summary>Reads 7z parts or byte slices of one archive as a single stream. A name-only format, such as Brotli, is
    /// recognized from the first path's name without its numeric suffix.</summary>
    private static ArchiveReader OpenSlices(IReadOnlyList<string> paths, ArchiveReaderOptions? options, CancellationToken token,
        ArchiveFormatKind? format) {
        using Stream source = ArchiveVolumeStream.Open(paths, token);
        string name = ArchiveVolumeStream.IsNumberedStart(paths[0]) ? ArchiveVolumeStream.NumberedSourceName(paths[0]) : Path.GetFileName(paths[0]);
        return Open(source, options, token, options?.SourceName ?? name, format);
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
