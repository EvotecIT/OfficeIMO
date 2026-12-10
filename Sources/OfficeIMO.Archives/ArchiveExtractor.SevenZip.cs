using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Extracts a bounded sequence of numeric 7z volumes starting with the .7z.001 path.</summary>
    internal static ArchiveExtractionResult ExtractSevenZipVolumes(string firstVolumePath, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        using Stream source = SevenZipVolumeStream.Open(firstVolumePath, cancellationToken);
        return ExtractSevenZipVolumes(source, destinationDirectory, options, cancellationToken);
    }

    /// <summary>Extracts the supplied 7z parts in order from their current positions, leaving each part open.</summary>
    internal static ArchiveExtractionResult ExtractSevenZipVolumes(IReadOnlyList<Stream> orderedVolumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        using Stream source = SevenZipVolumeStream.Open(orderedVolumes, cancellationToken);
        return ExtractSevenZipVolumes(source, destinationDirectory, options, cancellationToken);
    }

    private static ArchiveExtractionResult ExtractSevenZipVolumes(Stream source, string destinationDirectory,
        ArchiveExtractionOptions? options, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        token.ThrowIfCancellationRequested();
        RequireAllowedFormat(limits, ArchiveFormatKind.SevenZip);
        var output = ResolveDestination(destinationDirectory, limits);
        using Stream snapshot = ArchiveFormatReader.Snapshot(source, limits, token);
        return Extract(snapshot, output, limits, null, token, inputAdmitted: true, formatHint: ArchiveFormatKind.SevenZip);
    }

    private static void ExtractSevenZip(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        long stagedBytes = total;
        using var archive = SevenZipArchive.Open(source, limits, token);
        var selected = new List<SevenZipArchiveEntry>();
        archive.ExtractTo(entry => {
            ArchiveLimits.Add(ref stagedBytes, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            Record(files, new ExtractedArchiveFile(entry.RelativePath, entry.Length), limits);
            selected.Add(entry);
            return OpenStagedArchiveFile(staging, entry.RelativePath);
        }, token);
        foreach (SevenZipArchiveEntry entry in selected) {
            token.ThrowIfCancellationRequested();
            ApplyFileMetadata(staging, entry.RelativePath, entry.LastWriteTime, entry.UnixMode, limits);
        }
        if (limits.Include == null) {
            var directories = archive.List().Where(entry => entry.Kind == ArchiveEntryKind.Directory)
                .Select(entry => (entry.RelativePath, entry.LastWriteTime)).ToList();
            PublishDirectories(staging, directories, token);
        }
        total = stagedBytes;
    }
}
