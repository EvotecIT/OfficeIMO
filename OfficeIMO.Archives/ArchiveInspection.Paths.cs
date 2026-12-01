namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    /// <summary>Validates authored paths for portable output and returns normalized names indexed by source ordinal.
    /// An explicit TAR root directory has no relative path. Links are checked by name only, and no content is read.
    /// MSI target aliases retain their own extraction contract.</summary>
    public IReadOnlyList<string?> GetPortablePaths(CancellationToken cancellationToken = default) {
        lock (_gate) {
            ThrowIfDisposed();
            cancellationToken.ThrowIfCancellationRequested();
            if (Format == ArchiveFormat.Msi) throw new NotSupportedException("MSI target aliases require MSI-specific extraction.");
            var paths = new ArchivePaths(_limits, _limits.Metadata);
            var results = new string?[Entries.Count];
            foreach (ArchiveInspectionEntry entry in Entries) {
                cancellationToken.ThrowIfCancellationRequested();
                string? name = entry.AuthoredPath ?? entry.RawName;
                if (_tar?.IsTar == true) name = TarArchiveContent.RelativeName(name);
                else if (Format == ArchiveFormat.Zip && entry.IsDirectory) name = name.Substring(0, name.Length - 1);
                if (name == null && entry.IsDirectory) continue;
                if (name == null) throw new InvalidDataException("A regular archive member is missing its relative path.");
                results[entry.Ordinal] = entry.IsDirectory ? paths.AddDirectory(name) : paths.Add(name);
            }
            return Array.AsReadOnly(results);
        }
    }
}
