namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    private static void ExtractPackage(Stream source, ArchiveFormatKind format, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        var index = PackageArchiveIndex.Open(source, limits, format, boundDeclaredMembers: false, token);
        var paths = new ArchivePaths(limits, limits.Metadata);
        var directories = new List<(string Path, DateTimeOffset? LastWriteTime)>();
        var buffer = new byte[StagingCopyBufferSize];
        foreach (ArchiveEntry entry in index.Entries) {
            token.ThrowIfCancellationRequested();
            if (entry.IsAssociatedFile) continue;
            string? authored = format == ArchiveFormatKind.Cpio ? CpioArchiveDirectory.RelativeName(entry.RawName) : entry.RawName;
            if (entry.IsDirectory) {
                if (authored == null) continue;
                string directory = paths.AddDirectory(authored.TrimEnd('/'));
                if (limits.Include == null) directories.Add((directory, entry.LastWriteTime));
                continue;
            }
            string path = paths.Add(authored ?? entry.RawName);
            if (!limits.Select(path)) continue;
            if (entry.Kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink) {
                string? target = entry.LinkTarget;
                if (format == ArchiveFormatKind.Cpio && entry.Kind == ArchiveEntryKind.HardLink && target != null)
                    target = CpioArchiveDirectory.RelativeName(target);
                limits.LinkPlan.Add(limits.Links, path, entry.Kind, target, ArchiveFormat.From(format).ToString());
                continue;
            }
            if (!entry.CanRead) throw new NotSupportedException(entry.Diagnostic!.Message + " " + entry.RawName);
            limits.CheckEntry(entry.Length);
            ArchiveLimits.Add(ref total, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            index.ReservePayload(entry.Ordinal, token);
            using (var output = OpenStagedArchiveFile(staging, path))
                index.CopyPayload(entry.Ordinal, output, buffer, token);
            Record(files, new ExtractedArchiveFile(path, entry.Length), limits);
            ApplyFileMetadata(staging, path, entry.LastWriteTime, entry.UnixMode, limits);
        }
        PublishDirectories(staging, directories, token);
    }
}
