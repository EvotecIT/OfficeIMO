using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    private static void ExtractTar(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        using TarSource tar = TarSource.Open(source, limits, token);
        ExtractTar(tar, staging, limits, files, ref total, token);
    }

    private static void ExtractTar(TarSource tar, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        foreach (var (entry, path) in tar.SelectFiles(limits, token, rejectLinks: true)) {
            token.ThrowIfCancellationRequested();
            using var payload = new SeekableReadWindowStream(tar.Stream, entry.DataOffset, entry.Length);
            WriteStream(staging, path, payload, entry.Length, limits, files, ref total, token);
        }
    }

    private static void ExtractGZip(Stream source, string package, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        using var staged = new ArchiveSpillStream();
        source.Position = 0;
        GZipReadResult result = GZipContent.Decompress(source, staged, Math.Min(limits.Entry, limits.Expanded), limits,
            limits.Entry <= limits.Expanded ? nameof(ArchiveExtractionOptions.MaxEntryBytes) : nameof(ArchiveExtractionOptions.MaxExpandedBytes), token);
        limits.Operation.AdmitEntries(1);
        string name = !string.IsNullOrEmpty(result.FileName) ? result.FileName!
            : package.EndsWith(".gz", StringComparison.OrdinalIgnoreCase) && Path.GetFileName(package).Length > 3
                ? Path.GetFileNameWithoutExtension(package) : "content";
        string path = new ArchivePaths(limits).Add(name);
        if (!limits.Select(path)) return;
        limits.Operation.Select(staged.Length);
        staged.Position = 0;
        WriteStream(staging, path, staged, staged.Length, limits, files, ref total, token);
    }

    /// <summary>Extracts a single Zstandard, xz or lzip file from its decoded content. These formats store no file name, so
    /// the package name without its suffix is used, or "content".</summary>
    private static void ExtractCompressedFile(StreamCodec codec, TarSource content, string package, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        long length = content.Stream.Length;
        bool entryLimit = limits.Entry <= limits.Expanded;
        ArchiveLimits.Check(length, entryLimit ? limits.Entry : limits.Expanded,
            entryLimit ? nameof(ArchiveExtractionOptions.MaxEntryBytes) : nameof(ArchiveExtractionOptions.MaxExpandedBytes));
        limits.Operation.AdmitEntries(1);
        string suffix = StreamCodecs.Suffix(codec);
        string file = Path.GetFileName(package);
        string name = file.EndsWith(suffix, StringComparison.OrdinalIgnoreCase) && file.Length > suffix.Length
            ? file.Substring(0, file.Length - suffix.Length) : "content";
        string path = new ArchivePaths(limits).Add(name);
        if (!limits.Select(path)) return;
        limits.Operation.Select(length);
        content.Stream.Position = 0;
        WriteStream(staging, path, content.Stream, length, limits, files, ref total, token);
    }
}
