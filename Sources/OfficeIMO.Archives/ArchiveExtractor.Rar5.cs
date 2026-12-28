using OfficeIMO.Archives.Rar5;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts a complete RAR5 set supplied in volume order. Publishes only after all selected
    /// supported members pass integrity and path checks. Archive links and ownership are not applied on disk.</summary>
    internal static ArchiveExtractionResult ExtractRar5Volumes(IReadOnlyList<string> volumePaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        cancellationToken.ThrowIfCancellationRequested();
        int count = volumePaths.Count;
        if (count == 0) throw new ArgumentException("Supply at least one RAR5 volume.", nameof(volumePaths));
        ArchiveLimits.Check(count, Rar5Archive.MaxVolumeCount, "MaxVolumeCount");
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        return Publish(ResolveDestination(destinationDirectory, limits), limits, ArchiveFormatKind.Rar5, cancellationToken, ExtractInto);

        long ExtractInto(string staging, List<ExtractedArchiveFile> files) {
            var sources = new List<Stream>(count);
            long total = 0;
            try {
                for (int i = 0; i < count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string path = volumePaths[i];
                    ArgumentException.ThrowIfNullOrWhiteSpace(path);
                    var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                    sources.Add(source);
                    ArchiveLimits.Add(ref total, source.Length, limits.Input, nameof(ArchiveExtractionOptions.MaxInputBytes));
                    limits.Operation.AdmitInput(source.Length);
                }
                return StageRar5(Rar5Archive.Open(sources, limits, cancellationToken), staging, limits, files, cancellationToken);
            } finally {
                foreach (Stream source in sources) source.Dispose();
            }
        }
    }

    private static long StageRar5(Rar5Archive archive, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, CancellationToken token) {
        long staged = 0;
        archive.CopySelection((path, length, lastWriteTime, copy) => {
            limits.CheckEntry(length);
            ArchiveLimits.Add(ref staged, length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            using (FileStream output = OpenStagedArchiveFile(staging, path, limits)) {
                copy(output);
                if (output.Length != length) throw ArchiveCorruption.Create("Archive member length differs from its declared size.");
                // The archived time lets OverwriteIfNewer compare against the member, not the extraction time.
                ApplyFileMetadata(output, staging, path, lastWriteTime, null, limits);
            }
            Record(files, new ExtractedArchiveFile(path, length, lastWriteTime), limits);
        }, path => {
            string target = Path.GetFullPath(Path.Combine(staging, path.Replace('/', Path.DirectorySeparatorChar)));
            ArchivePaths.RejectLinks(target, staging);
            Directory.CreateDirectory(target);
            ArchivePaths.RejectLinks(target, staging);
        }, token, (path, kind, target, directory) => limits.LinkPlan.Add(limits.Links, path, kind, target, "RAR5", directory));
        return staged;
    }
}
