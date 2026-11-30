namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    private static void ExtractPackage(Stream source, ArchiveFormat format, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        var index = PackageArchiveIndex.Open(source, limits, format, boundDeclaredMembers: false, token);
        var paths = new ArchivePaths(limits, limits.Metadata);
        var directories = new List<(string Path, DateTimeOffset? LastWriteTime)>();
        var buffer = new byte[StagingCopyBufferSize];
        foreach (ArchiveInspectionEntry entry in index.Entries) {
            token.ThrowIfCancellationRequested();
            string? authored = format == ArchiveFormat.Cpio ? CpioArchiveDirectory.RelativeName(entry.RawName) : entry.RawName;
            if (entry.IsDirectory) {
                if (authored == null) continue;
                string directory = paths.AddDirectory(authored.TrimEnd('/'));
                if (limits.Include == null) directories.Add((directory, entry.LastWriteTime));
                continue;
            }
            string path = paths.Add(authored ?? entry.RawName);
            if (!limits.Select(path)) continue;
            if (!entry.CanRead) throw new NotSupportedException(entry.Diagnostic!.Message + " " + entry.RawName);
            limits.CheckEntry(entry.Length);
            ArchiveLimits.Add(ref total, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            index.ReservePayload(entry.Ordinal, token);
            string target = StagingPath(staging, path);
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            ArchivePaths.RejectLinks(target, staging);
            using (var output = new FileStream(target, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                index.CopyPayload(entry.Ordinal, output, buffer, token);
            files.Add(new ExtractedArchiveFile(path, entry.Length));
            ApplyFileMetadata(staging, path, entry.LastWriteTime, entry.UnixMode, limits);
        }
        PublishDirectories(staging, directories, token);
    }
}
