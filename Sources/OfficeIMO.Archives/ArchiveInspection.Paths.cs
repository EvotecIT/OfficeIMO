namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    /// <summary>Validates authored paths for portable output and returns normalized names indexed by source ordinal.
    /// An explicit TAR or cpio root directory and an ISO 9660 associated file have no output path. Links are checked by name only, and no content is read.
    /// MSI target aliases retain their own extraction contract.</summary>
    /// <param name="cancellationToken">Cancellation during path validation.</param>
    /// <param name="normalizeContainedZipPaths">Normalize contained ZIP dot segments before checking collisions. Traversal
    /// above the archive root is always refused.</param>
    public IReadOnlyList<string?> GetPortablePaths(CancellationToken cancellationToken = default, bool normalizeContainedZipPaths = false) {
        try {
            lock (_gate) {
                ThrowIfDisposed();
                cancellationToken.ThrowIfCancellationRequested();
                if (Kind == ArchiveFormatKind.Msi) throw new NotSupportedException("MSI target aliases require MSI-specific extraction.");
                var paths = new ArchivePaths(_limits, _limits.Metadata);
                var results = new string?[Entries.Count];
                foreach (ArchiveEntry entry in Entries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (entry.IsAssociatedFile) continue;
                    string? name = entry.AuthoredPath ?? entry.RawName;
                    if (_tar?.IsTar == true) name = TarArchiveContent.RelativeName(name);
                    else if (Kind == ArchiveFormatKind.Cpio) name = CpioArchiveDirectory.RelativeName(entry.RawName);
                    else if (Kind == ArchiveFormatKind.Zip) {
                        if (entry.IsDirectory) name = name.Substring(0, name.Length - 1);
                        if (normalizeContainedZipPaths) name = NormalizeContainedZipPath(name);
                    }
                    if (name == null && entry.IsDirectory) continue;
                    if (name == null) throw new ArchiveCorruptionException("A regular archive member is missing its relative path.");
                    if (Kind is (ArchiveFormatKind.Cpio or ArchiveFormatKind.Iso9660) && entry.IsDirectory) name = name.TrimEnd('/', '\\');
                    results[entry.Ordinal] = entry.IsDirectory ? paths.AddDirectory(name) : paths.Add(name);
                }
                return Array.AsReadOnly(results);
            }
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    private static string? NormalizeContainedZipPath(string name) {
        string normalized = name.Replace('\\', '/');
        if (normalized.StartsWith("/", StringComparison.Ordinal))
            throw new ArchiveCorruptionException("A ZIP member uses an absolute path: " + name);
        var segments = new List<string>();
        foreach (string segment in normalized.Split('/')) {
            if (segment == "." || segment.Length == 0) continue;
            if (segment == "..") {
                if (segments.Count == 0) throw new ArchiveCorruptionException("A ZIP member path resolves outside the archive root: " + name);
                segments.RemoveAt(segments.Count - 1);
            } else {
                ArchivePaths.ValidateSegment(segment);
                segments.Add(segment);
            }
        }
        return segments.Count == 0 ? null : string.Join("/", segments);
    }
}
