using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts one explicitly ordered ZIP, 7z, CAB, legacy RAR or RAR5 volume set.
    /// Uses only the supplied paths and publishes the selected files together to a new or empty destination.</summary>
    public static ArchiveExtractionResult ExtractVolumes(ArchiveFormat format, IReadOnlyList<string> volumePaths,
        string destinationDirectory, ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        format switch {
            ArchiveFormat.Zip => ExtractZipVolumes(volumePaths, destinationDirectory, options, cancellationToken),
            ArchiveFormat.SevenZip => ExtractSevenZipVolumePaths(volumePaths, destinationDirectory, options, cancellationToken),
            ArchiveFormat.Cab => ExtractCabinetVolumes(destinationDirectory, options, cancellationToken,
                limits => CabinetVolumeSources.Snapshot(volumePaths, limits, cancellationToken, out _)),
            ArchiveFormat.RarLegacy => ExtractRarLegacyVolumes(volumePaths, destinationDirectory, options, cancellationToken),
            ArchiveFormat.Rar5 => ExtractRar5Volumes(volumePaths, destinationDirectory, options, cancellationToken),
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "This archive format does not accept an ordered volume set.")
        };

    private static ArchiveExtractionResult ExtractSevenZipVolumePaths(IReadOnlyList<string> paths, string destinationDirectory,
        ArchiveExtractionOptions? options, CancellationToken token) {
        using Stream source = SevenZipVolumeStream.Open(paths, token);
        return ExtractSevenZipVolumes(source, destinationDirectory, options, token);
    }
}
