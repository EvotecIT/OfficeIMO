using OfficeIMO.Archives.LinuxPackages;
using OfficeIMO.Archives.Xar;

namespace OfficeIMO.Archives;

internal static partial class ArchiveExtractor {
    private static void ExtractPackage(Stream source, ArchiveFormatKind format, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> extracted, ref long total, CancellationToken token) {
        if (format == ArchiveFormatKind.Rpm) {
            PackageArchiveIndex files = new RpmPackage(source, limits, token).OpenPayload(boundDeclaredMembers: false, token, out Stream payload);
            using (payload) ExtractPackage(files, format, staging, limits, extracted, ref total, token);
            return;
        }
        ExtractPackage(PackageArchiveIndex.Open(source, limits, format, boundDeclaredMembers: false, token), format, staging, limits, extracted,
            ref total, token);
    }

    /// <summary>Extracts an indexed XAR archive, or the files that an installer package installs. Its scripts are not written.</summary>
    private static void ExtractXar(PackageArchiveIndex xar, ArchiveFormatKind format, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        if (format == ArchiveFormatKind.Xar) {
            ExtractPackage(xar, format, staging, limits, files, ref total, token);
            return;
        }
        PackageArchiveIndex installed = InstallerPackage.Open(xar, limits, boundDeclaredMembers: false, token, out Stream payload);
        using (payload) ExtractPackage(installed, format, staging, limits, files, ref total, token);
    }

    /// <summary>Extracts the files a Debian package installs. Its control files and scripts are not written.</summary>
    private static void ExtractDeb(Stream source, string staging, ArchiveLimits limits, List<ExtractedArchiveFile> files,
        ref long total, CancellationToken token) {
        using TarSource data = new DebPackage(source, limits, token).OpenData(token);
        ExtractTar(data, staging, limits, files, ref total, token);
    }

    private static void ExtractPackage(PackageArchiveIndex index, ArchiveFormatKind format, string staging, ArchiveLimits limits,
        List<ExtractedArchiveFile> files, ref long total, CancellationToken token) {
        var paths = new ArchivePaths(limits, limits.Metadata);
        var directories = new List<(string Path, DateTimeOffset? LastWriteTime)>();
        foreach (ArchiveEntry entry in index.Entries) {
            token.ThrowIfCancellationRequested();
            if (entry.IsAssociatedFile) continue;
            string? authored = PackageArchiveIndex.RelativeName(format, entry.RawName);
            if (entry.IsDirectory) {
                if (authored == null) continue;
                if (paths.Select(authored.TrimEnd('/'), ArchiveEntryKind.Directory) is { } directory)
                    directories.Add((directory, entry.LastWriteTime));
                continue;
            }
            if (paths.Select(authored ?? entry.RawName, entry.Kind) is not { } path) continue;
            if (entry.Kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink) {
                if (limits.Links == ArchiveExtractionLink.Create && entry.Diagnostic?.Code == PackageArchiveIndex.LinkChecksumDiagnostic)
                    throw ArchiveCorruption.Create(entry.Diagnostic.Message + " " + entry.RawName);
                string? target = entry.LinkTarget;
                if (entry.Kind == ArchiveEntryKind.HardLink && target != null) target = PackageArchiveIndex.RelativeName(format, target);
                limits.LinkPlan.Add(limits.Links, path, entry.Kind, target, ArchiveFormat.From(format).ToString(),
                    entry.LinkTargetIsDirectory);
                continue;
            }
            if (!entry.CanRead) throw new NotSupportedException(entry.Diagnostic!.Message + " " + entry.RawName);
            limits.CheckEntry(entry.Length);
            ArchiveLimits.Add(ref total, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            index.ReservePayload(entry.Ordinal, token);
            using (var output = OpenStagedArchiveFile(staging, path, limits)) {
                index.CopyPayload(entry.Ordinal, output, limits.StagingBuffer, token);
                ApplyFileMetadata(output, staging, path, entry.LastWriteTime, entry.UnixMode, limits);
            }
            Record(files, new ExtractedArchiveFile(path, entry.Length, entry.LastWriteTime), limits);
        }
        PublishDirectories(staging, directories, token);
    }
}
