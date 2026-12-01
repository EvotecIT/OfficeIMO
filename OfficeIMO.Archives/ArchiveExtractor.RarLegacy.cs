using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

public static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts a complete legacy RAR set supplied in contiguous volume order. Accepts authored
    /// .partNN.rar or .rar/.rNN filenames. Files are staged privately and published only after selected data verifies.</summary>
    public static ArchiveExtractionResult ExtractRarLegacyVolumes(IReadOnlyList<string> volumePaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        RarLegacyVolumeSources.WithPaths(volumePaths, cancellationToken, (sources, newNaming) =>
            ExtractRarLegacyVolumes(sources, destinationDirectory, options, cancellationToken, newNaming));

    /// <summary>Verifies and extracts a complete legacy RAR set from caller-owned volumes. Each source is consumed
    /// from its current position through EOF and left open. Files are published only after complete verification.</summary>
    public static ArchiveExtractionResult ExtractRarLegacyVolumes(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        ExtractRarLegacyVolumes(volumes, destinationDirectory, options, cancellationToken, expectedNewNaming: null);

    private static ArchiveExtractionResult ExtractRarLegacyVolumes(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options, CancellationToken token, bool? expectedNewNaming) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        token.ThrowIfCancellationRequested();
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        var output = ResolveDestination(destinationDirectory);
        if (limits.AllowedFormats != null && !limits.AllowedFormats.Contains(ArchiveFormat.RarLegacy))
            throw NotAllowed(ArchiveFormat.RarLegacy);
        Stream[] snapshots = RarLegacyVolumeSources.Snapshot(volumes, limits, token);
        try {
            var archive = RarLegacyArchive.Open(snapshots, limits, token, expectedNewNaming: expectedNewNaming);
            return Publish(output, limits, ArchiveFormat.RarLegacy, token,
                (staging, files) => StageRarLegacy(archive, staging, limits, files, token));
        } finally {
            foreach (Stream snapshot in snapshots) snapshot.Dispose();
        }
    }

    private static long StageRarLegacy(RarLegacyArchive archive, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, CancellationToken token) {
        var selected = ArchiveReader.SelectRarLegacy(archive, limits, token);
        long total = 0;
        foreach (int ordinal in selected) {
            var member = archive.Members[ordinal];
            using FileStream output = OpenStagedArchiveFile(staging, member.RelativePath);
            archive.CopyMember(ordinal, output, token);
            files.Add(new ExtractedArchiveFile(member.RelativePath, member.Length));
            total += member.Length;
        }
        archive.EnsureFooterChecks(token);
        if (limits.Include == null) {
            foreach (var member in archive.Members) {
                token.ThrowIfCancellationRequested();
                if (!member.IsDirectory) continue;
                string target = StagingPath(staging, member.RelativePath);
                ArchivePaths.RejectLinks(target, staging);
                Directory.CreateDirectory(target);
                ArchivePaths.RejectLinks(target, staging);
            }
        }
        return total;
    }
}
