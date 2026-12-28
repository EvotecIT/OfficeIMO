namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Validates authored paths for portable output and returns normalized names indexed by source ordinal.
    /// An explicit ZIP, TAR, cpio or package root directory and data associated with another file have no output path. Links are checked by name only, and no content is read.
    /// MSI target aliases retain their own extraction contract.</summary>
    /// <param name="normalizeContainedZipPaths">Normalize contained ZIP dot segments before checking collisions. Traversal
    /// above the archive root is always refused.</param>
    /// <param name="cancellationToken">Cancellation during path validation.</param>
    internal IReadOnlyList<string?> GetPortablePaths(bool normalizeContainedZipPaths = false, CancellationToken cancellationToken = default) {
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
                    else if (_package != null) name = PackageArchiveIndex.RelativeName(Kind, entry.RawName);
                    else if (Kind == ArchiveFormatKind.Zip) {
                        if (entry.IsDirectory) name = name.Substring(0, name.Length - 1);
                        if (normalizeContainedZipPaths) name = NormalizeContainedZipPath(name);
                        else if (entry.IsDirectory && ArchivePaths.IsRoot(name)) name = null;
                    }
                    if (name == null && entry.IsDirectory) continue;
                    if (name == null) throw ArchiveCorruption.Create("A regular archive member is missing its relative path.");
                    if (Kind is (ArchiveFormatKind.Cpio or ArchiveFormatKind.Rpm or ArchiveFormatKind.Iso9660 or ArchiveFormatKind.Wim
                            or ArchiveFormatKind.Xar or ArchiveFormatKind.Pkg) && entry.IsDirectory) name = name.TrimEnd('/', '\\');
                    results[entry.Ordinal] = entry.IsDirectory ? paths.AddDirectory(name) : paths.Add(name);
                }
                return Array.AsReadOnly(results);
            }
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    private static string? NormalizeContainedZipPath(string name) {
        string normalized = name.Replace('\\', '/');
        if (normalized.StartsWith("/", StringComparison.Ordinal))
            throw ArchiveCorruption.Create("A ZIP member uses an absolute path: " + name);
        var segments = new List<string>();
        foreach (string segment in normalized.Split('/')) {
            if (segment == "." || segment.Length == 0) continue;
            if (segment == "..") {
                if (segments.Count == 0) throw ArchiveCorruption.Create("A ZIP member path resolves outside the archive root: " + name);
                segments.RemoveAt(segments.Count - 1);
            } else {
                ArchivePaths.ValidateSegment(segment);
                segments.Add(segment);
            }
        }
        return segments.Count == 0 ? null : string.Join("/", segments);
    }
}
