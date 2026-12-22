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
        using var archive = SevenZipArchive.Open(source, limits, token,
            validatePaths: limits.UnsupportedMembers == ArchiveUnsupportedMember.Fail);
        IReadOnlyList<SevenZipArchiveEntry> members = archive.List();
        string?[] targets = ArchivePaths.Select(limits, members.Count,
            ordinal => (members[ordinal].Name, members[ordinal].RelativePath, members[ordinal].Kind), token);
        var selected = new List<SevenZipArchiveEntry>();
        Func<SevenZipArchiveEntry, bool> select = entry => targets[entry.Ordinal] != null;
        if (limits.Links != ArchiveExtractionLink.Refuse) {
            // Links leave the file selection; their targets are the member content, read separately.
            var links = members.Where(entry => entry.Kind == ArchiveEntryKind.SymbolicLink && targets[entry.Ordinal] != null).ToList();
            select = entry => entry.Kind != ArchiveEntryKind.SymbolicLink && targets[entry.Ordinal] != null;
            if (links.Count != 0) {
                foreach (SevenZipArchiveEntry link in links)
                    ArchiveLimits.Check(link.Length, 4L * limits.PathLength, nameof(ArchiveExtractionOptions.MaxPathLength));
                archive.Read((entry, target) => limits.LinkPlan.Add(limits.Links, targets[entry.Ordinal]!, ArchiveEntryKind.SymbolicLink,
                    System.Text.Encoding.UTF8.GetString(target), "7z"), token,
                    entry => entry.Kind == ArchiveEntryKind.SymbolicLink && targets[entry.Ordinal] != null, allowSymbolicLinks: true);
            }
        }
        archive.ExtractTo(entry => {
            ArchiveLimits.Add(ref stagedBytes, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            Record(files, new ExtractedArchiveFile(targets[entry.Ordinal]!, entry.Length), limits);
            selected.Add(entry);
            return OpenStagedArchiveFile(staging, targets[entry.Ordinal]!);
        }, token, select);
        foreach (SevenZipArchiveEntry entry in selected) {
            token.ThrowIfCancellationRequested();
            ApplyFileMetadata(staging, targets[entry.Ordinal]!, entry.LastWriteTime, entry.UnixMode, limits);
        }
        PublishDirectories(staging, members.Where(entry => entry.Kind == ArchiveEntryKind.Directory && targets[entry.Ordinal] != null)
            .Select(entry => (targets[entry.Ordinal]!, entry.LastWriteTime)).ToList(), token);
        total = stagedBytes;
    }
}
