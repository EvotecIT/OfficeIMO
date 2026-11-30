using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    private static void ExtractSevenZip(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        long stagedBytes = total;
        SevenZipArchive.Open(source, limits, token).ExtractTo(entry => {
            ArchiveLimits.Add(ref stagedBytes, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            FileStream output = OpenStagedArchiveFile(staging, entry.RelativePath);
            files.Add(new ExtractedArchiveFile(entry.RelativePath, entry.Length));
            return output;
        }, token);
        total = stagedBytes;
    }
}
