using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Extracts a bounded sequence of numeric 7z volumes starting with the .7z.001 path.</summary>
    internal static ArchiveExtractionResult ExtractSevenZipVolumes(string firstVolumePath, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        using Stream source = ArchiveVolumeStream.Open(firstVolumePath, cancellationToken);
        return ExtractSevenZipVolumes(source, destinationDirectory, options, cancellationToken);
    }

    /// <summary>Extracts the supplied 7z parts in order from their current positions, leaving each part open.</summary>
    internal static ArchiveExtractionResult ExtractSevenZipVolumes(IReadOnlyList<Stream> orderedVolumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        using Stream source = ArchiveVolumeStream.Open(orderedVolumes, cancellationToken);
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
        Func<SevenZipArchiveEntry, bool>? select = null;
        if (limits.Links != ArchiveExtractionLink.Refuse) {
            // Links leave the file selection; their targets are the member content, read separately.
            var links = archive.List().Where(entry => entry.Kind == ArchiveEntryKind.SymbolicLink && limits.Select(entry.RelativePath))
                .ToDictionary(entry => entry.RelativePath, StringComparer.Ordinal);
            select = entry => entry.Kind != ArchiveEntryKind.SymbolicLink && limits.Select(entry.RelativePath);
            if (links.Count != 0) {
                foreach (SevenZipArchiveEntry link in links.Values)
                    ArchiveLimits.Check(link.Length, 4L * limits.PathLength, nameof(ArchiveExtractionOptions.MaxPathLength));
                archive.Read((entry, target) => limits.LinkPlan.Add(limits.Links, entry.RelativePath, ArchiveEntryKind.SymbolicLink,
                    System.Text.Encoding.UTF8.GetString(target), "7z"), token, entry => links.ContainsKey(entry.RelativePath), allowSymbolicLinks: true);
            }
        }
        archive.ExtractTo(entry => {
            ArchiveLimits.Add(ref stagedBytes, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            Record(files, new ExtractedArchiveFile(entry.RelativePath, entry.Length), limits);
            selected.Add(entry);
            return OpenStagedArchiveFile(staging, entry.RelativePath);
        }, token, select);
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
