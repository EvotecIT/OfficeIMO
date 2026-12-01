using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    private static void ExtractSevenZip(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        long stagedBytes = total;
        using var archive = SevenZipArchive.Open(source, limits, token);
        var selected = new List<SevenZipArchiveEntry>();
        archive.ExtractTo(entry => {
            ArchiveLimits.Add(ref stagedBytes, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            files.Add(new ExtractedArchiveFile(entry.RelativePath, entry.Length));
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
