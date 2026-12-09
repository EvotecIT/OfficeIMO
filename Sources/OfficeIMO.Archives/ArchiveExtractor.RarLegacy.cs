using OfficeIMO.Archives.RarLegacy;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    /// <summary>Verifies and extracts a complete legacy RAR set supplied in contiguous volume order. Accepts authored
    /// .partNN.rar or .rar/.rNN filenames. Each source file closes after copying to the private input snapshot.
    /// Extracted files are published only after selected data verifies.</summary>
    internal static ArchiveExtractionResult ExtractRarLegacyVolumes(IReadOnlyList<string> volumePaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        ExtractRarLegacyVolumes(destinationDirectory, options, cancellationToken,
            limits => RarLegacyVolumeSources.SnapshotPaths(volumePaths, limits, cancellationToken));

    /// <summary>Verifies and extracts a complete legacy RAR set from caller-owned volumes. Each source is consumed
    /// from its current position through EOF and left open. Files are published only after complete verification.</summary>
    internal static ArchiveExtractionResult ExtractRarLegacyVolumes(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        ExtractRarLegacyVolumes(destinationDirectory, options, cancellationToken,
            limits => RarLegacyVolumeSources.Snapshot(volumes, limits, cancellationToken));

    private static ArchiveExtractionResult ExtractRarLegacyVolumes(string destinationDirectory,
        ArchiveExtractionOptions? options, CancellationToken token, Func<ArchiveLimits, RarLegacyVolumeSources> snapshot) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationDirectory);
        token.ThrowIfCancellationRequested();
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        var output = ResolveDestination(destinationDirectory, limits);
        RequireAllowedFormat(limits, ArchiveFormatKind.RarLegacy);
        using var snapshots = snapshot(limits);
        var archive = RarLegacyArchive.Open(snapshots.Volumes, limits, token, expectedNewNaming: snapshots.NewNaming);
        return Publish(output, limits, ArchiveFormatKind.RarLegacy, token,
            (staging, files) => StageRarLegacy(archive, staging, limits, files, token));
    }

    private static long StageRarLegacy(RarLegacyArchive archive, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, CancellationToken token) {
        var selected = ArchiveFormatReader.SelectRarLegacy(archive, limits, token);
        if (archive.HasSolidGroups) {
            var selection = archive.PlanSelection(selected, token);
            archive.CopySelectedPayloads(selection, WriteMember, token);
        } else {
            foreach (int ordinal in selected)
                WriteMember(ordinal, output => archive.CopyMember(ordinal, output, token));
        }

        long total = 0;
        foreach (int ordinal in selected) {
            var member = archive.Members[ordinal];
            Record(files, new ExtractedArchiveFile(member.RelativePath, member.Length), limits);
            total = checked(total + member.Length);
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

        void WriteMember(int ordinal, Action<Stream> copy) {
            var member = archive.Members[ordinal];
            using (FileStream output = OpenStagedArchiveFile(staging, member.RelativePath))
                copy(output);
            // The DOS modification time keeps the time in the low word and the date in the high word.
            uint dos = member.Identity.Time;
            ApplyFileMetadata(staging, member.RelativePath, ArchiveTimestamp.ReadZipDos((ushort)(dos >> 16), (ushort)dos),
                member.UnixMode, limits);
        }
    }
}
