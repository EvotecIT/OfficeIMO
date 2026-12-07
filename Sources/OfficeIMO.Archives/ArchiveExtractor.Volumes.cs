using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts one ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set into a new or empty destination.
    /// The format is detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance.
    /// Only the supplied paths are opened, except that a single
    /// <c>.7z.001</c> path also opens its consecutively numbered siblings. Selected files are published together.</summary>
    /// <exception cref="NotSupportedException">The first volume is not a supported multi-volume container.</exception>
    public static ArchiveExtractionResult ExtractVolumes(IReadOnlyList<string> volumePaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumePaths);
            if (volumePaths.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumePaths));
            return ArchiveVolumes.Detect(volumePaths, options?.MaxSevenZipPrefixBytes ?? 0, options?.MaxZipPrefixBytes ?? 0,
                cancellationToken) switch {
                ArchiveFormatKind.Zip => ExtractZipVolumes(volumePaths, destinationDirectory, options, cancellationToken),
                ArchiveFormatKind.SevenZip when ArchiveInspector.IsNumberedSevenZipStart(volumePaths) =>
                    ExtractSevenZipVolumes(volumePaths[0], destinationDirectory, options, cancellationToken),
                ArchiveFormatKind.SevenZip => ExtractSevenZipVolumePaths(volumePaths, destinationDirectory, options, cancellationToken),
                ArchiveFormatKind.Cab => ExtractCabinetVolumes(destinationDirectory, options, cancellationToken,
                    limits => CabinetVolumeSources.Snapshot(volumePaths, limits, cancellationToken, out _)),
                ArchiveFormatKind.RarLegacy => ExtractRarLegacyVolumes(volumePaths, destinationDirectory, options, cancellationToken),
                _ => ExtractRar5Volumes(volumePaths, destinationDirectory, options, cancellationToken)
            };
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Verifies and extracts one ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set from caller-owned streams.
    /// The format is detected from the first volume, or from a signature within the configured 7z or ZIP prefix allowance.
    /// Seekable streams are read from their beginning and their positions restored on success or failure; nonseekable
    /// streams are consumed from their current positions. All streams remain open.</summary>
    /// <exception cref="NotSupportedException">The first volume is not a supported multi-volume container.</exception>
    public static ArchiveExtractionResult ExtractVolumes(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(volumes);
            if (volumes.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumes));
            long[] positions = ArchiveVolumes.Rewind(volumes);
            try {
                IReadOnlyList<Stream> ordered = volumes;
                ArchiveFormatKind format = ArchiveVolumes.Detect(ref ordered, options?.MaxSevenZipPrefixBytes ?? 0,
                    options?.MaxZipPrefixBytes ?? 0, options?.MaxInputBytes ?? long.MaxValue, cancellationToken);
                return format switch {
                    ArchiveFormatKind.Zip => ExtractZipVolumes(ordered, destinationDirectory, options, cancellationToken),
                    ArchiveFormatKind.SevenZip => ExtractSevenZipVolumes(ordered, destinationDirectory, options, cancellationToken),
                    ArchiveFormatKind.Cab => ExtractCabinetVolumes(ordered, destinationDirectory, options, cancellationToken),
                    ArchiveFormatKind.RarLegacy => ExtractRarLegacyVolumes(ordered, destinationDirectory, options, cancellationToken),
                    _ => ExtractRar5Volumes(ordered, destinationDirectory, options, cancellationToken)
                };
            } finally { ArchiveVolumes.Restore(volumes, positions); }
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Verifies and extracts a RAR5 set from caller-owned streams, read from their beginning when seekable.</summary>
    internal static ArchiveExtractionResult ExtractRar5Volumes(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        return Publish(ResolveDestination(destinationDirectory), limits, ArchiveFormatKind.Rar5, cancellationToken, (staging, files) => {
            using Rar5VolumeSnapshots snapshots = Rar5VolumeSnapshots.Create(volumes, limits, cancellationToken, restoreSeekablePositions: true);
            return StageRar5(Rar5Archive.Open(snapshots.Volumes, limits, cancellationToken), staging, limits, files, cancellationToken);
        });
    }

    private static ArchiveExtractionResult ExtractSevenZipVolumePaths(IReadOnlyList<string> paths, string destinationDirectory,
        ArchiveExtractionOptions? options, CancellationToken token) {
        using Stream source = SevenZipVolumeStream.Open(paths, token);
        return ExtractSevenZipVolumes(source, destinationDirectory, options, token);
    }
}
