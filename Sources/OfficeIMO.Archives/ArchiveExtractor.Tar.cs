namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    private static void ExtractTar(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        using TarSource tar = TarSource.Open(source, limits, token);
        ExtractTar(tar, staging, limits, files, ref total, token);
    }

    private static void ExtractTar(TarSource tar, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        var directories = new List<(string Path, DateTimeOffset? LastWriteTime)>();
        foreach (var (entry, path) in tar.SelectFiles(limits, token, rejectLinks: true,
                     (member, path) => directories.Add((path, member.LastWriteTime)),
                     (member, path) => limits.LinkPlan.Add(limits.Links, path, member.Kind, member.LinkTarget, "TAR"))) {
            token.ThrowIfCancellationRequested();
            using var payload = entry.OpenPayload(tar.Stream, token);
            WriteStream(staging, path, payload, entry.Length, limits, files, ref total, token);
            ApplyFileMetadata(staging, path, entry.LastWriteTime, entry.Mode, limits);
        }
        PublishDirectories(staging, directories, token);
    }

    /// <summary>Extracts one verified compressed file using its stored name or the package name without its codec suffix.</summary>
    private static void ExtractCompressedFile(StreamCodec codec, TarSource content, string? sourceName, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        long length = content.Stream.Length;
        bool entryLimit = limits.Entry <= limits.Expanded;
        ArchiveLimits.Check(length, entryLimit ? limits.Entry : limits.Expanded,
            entryLimit ? nameof(ArchiveExtractionOptions.MaxEntryBytes) : nameof(ArchiveExtractionOptions.MaxExpandedBytes));
        if (codec != StreamCodec.LzmaAlone) limits.Operation.AdmitEntries(1);
        string name = StreamCodecs.FileName(codec, content.StoredName, sourceName);
        string path = new ArchivePaths(limits).Add(name);
        if (!limits.Select(path)) return;
        limits.Operation.Select(length);
        content.Stream.Position = 0;
        WriteStream(staging, path, content.Stream, length, limits, files, ref total, token);
        ApplyFileMetadata(staging, path, content.GZip?.ModificationTime, null, limits);
    }
}
