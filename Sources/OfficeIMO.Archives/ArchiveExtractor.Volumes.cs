using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts one ordered volume set into a new or empty destination. ZIP, 7z, CAB, legacy RAR and
    /// RAR5 sets are detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance;
    /// any other set is read as byte slices of one archive. Only the supplied paths are opened, except that a single
    /// <c>.001</c> path also opens its consecutively numbered siblings. Selected files are published together.</summary>
    /// <exception cref="NotSupportedException">The joined volumes are not a supported format.</exception>
    internal static ArchiveExtractionResult Extract(IReadOnlyList<string> volumePaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumePaths);
            if (volumePaths.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumePaths));
            if (volumePaths.Count == 1 && ArchiveVolumeStream.IsNumberedStart(volumePaths[0])) {
                using Stream numbered = ArchiveVolumeStream.Open(volumePaths[0], cancellationToken);
                return ExtractSlices(numbered, ArchiveVolumeStream.NumberedSourceName(volumePaths[0]), null, destinationDirectory, options,
                    cancellationToken);
            }
            return ArchiveVolumes.Detect(volumePaths, options?.MaxSevenZipPrefixBytes ?? 0, options?.MaxZipPrefixBytes ?? 0,
                cancellationToken) switch {
                ArchiveFormatKind.Zip => ExtractZipVolumes(volumePaths, destinationDirectory, options, cancellationToken),
                ArchiveFormatKind.Cab => ExtractCabinetVolumes(destinationDirectory, options, cancellationToken,
                    limits => CabinetVolumeSources.Snapshot(volumePaths, limits, cancellationToken, out _)),
                ArchiveFormatKind.RarLegacy => ExtractRarLegacyVolumes(volumePaths, destinationDirectory, options, cancellationToken),
                ArchiveFormatKind.Rar5 => ExtractRar5Volumes(volumePaths, destinationDirectory, options, cancellationToken),
                var format => ExtractSlicePaths(volumePaths, format, destinationDirectory, options, cancellationToken)
            };
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Verifies and extracts one ordered volume set from caller-owned streams. ZIP, 7z, CAB, legacy RAR and RAR5
    /// sets are detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance; any
    /// other set is read as byte slices of one archive.
    /// Seekable streams are read from their beginning and their positions restored on success or failure; nonseekable
    /// streams are consumed from their current positions. All streams remain open.</summary>
    /// <exception cref="NotSupportedException">The joined volumes are not a supported format.</exception>
    internal static ArchiveExtractionResult Extract(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumes);
            if (volumes.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumes));
            long[] positions = ArchiveVolumes.Rewind(volumes);
            try {
                IReadOnlyList<Stream> ordered = volumes;
                ArchiveFormatKind? format = ArchiveVolumes.Detect(ref ordered, options?.MaxSevenZipPrefixBytes ?? 0,
                    options?.MaxZipPrefixBytes ?? 0, options?.MaxInputBytes ?? long.MaxValue, cancellationToken);
                if (format is ArchiveFormatKind.Zip) return ExtractZipVolumes(ordered, destinationDirectory, options, cancellationToken);
                if (format is ArchiveFormatKind.Cab) return ExtractCabinetVolumes(ordered, destinationDirectory, options, cancellationToken);
                if (format is ArchiveFormatKind.RarLegacy) return ExtractRarLegacyVolumes(ordered, destinationDirectory, options, cancellationToken);
                if (format is ArchiveFormatKind.Rar5) return ExtractRar5Volumes(ordered, destinationDirectory, options, cancellationToken);
                using Stream joined = ArchiveVolumeStream.Open(ordered, cancellationToken);
                return ExtractSlices(joined, null, format, destinationDirectory, options, cancellationToken);
            } finally { ArchiveVolumes.Restore(volumes, positions); }
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Verifies and extracts a RAR5 set from caller-owned streams, read from their beginning when seekable.</summary>
    internal static ArchiveExtractionResult ExtractRar5Volumes(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        return Publish(ResolveDestination(destinationDirectory, limits), limits, ArchiveFormatKind.Rar5, cancellationToken, (staging, files) => {
            using Rar5VolumeSnapshots snapshots = Rar5VolumeSnapshots.Create(volumes, limits, cancellationToken, restoreSeekablePositions: true);
            return StageRar5(Rar5Archive.Open(snapshots.Volumes, limits, cancellationToken), staging, limits, files, cancellationToken);
        });
    }

    private static ArchiveExtractionResult ExtractSlicePaths(IReadOnlyList<string> paths, ArchiveFormatKind? format,
        string destinationDirectory, ArchiveExtractionOptions? options, CancellationToken token) {
        using Stream source = ArchiveVolumeStream.Open(paths, token);
        string name = ArchiveVolumeStream.IsNumberedStart(paths[0]) ? ArchiveVolumeStream.NumberedSourceName(paths[0]) : Path.GetFileName(paths[0]);
        return ExtractSlices(source, name, format, destinationDirectory, options, token);
    }

    /// <summary>Extracts 7z parts or byte slices of one archive, joined into one stream. A name-only format, such as Brotli,
    /// is recognized from the set's name.</summary>
    private static ArchiveExtractionResult ExtractSlices(Stream source, string? sourceName, ArchiveFormatKind? format,
        string destinationDirectory, ArchiveExtractionOptions? options, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        token.ThrowIfCancellationRequested();
        if (format.HasValue) RequireAllowedFormat(limits, format.Value);
        var output = ResolveDestination(destinationDirectory, limits);
        using Stream snapshot = ArchiveFormatReader.Snapshot(source, limits, token);
        return Extract(snapshot, output, limits, options?.SourceName ?? sourceName, token, inputAdmitted: true, formatHint: format);
    }
}
