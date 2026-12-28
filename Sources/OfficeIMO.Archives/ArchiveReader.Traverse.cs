using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Applies an ingestion selection policy to the inventory without reading member content. Members with unsafe paths,
    /// unreadable profiles, excessive depth, size or compression ratio are skipped with a diagnostic; limits on the accepted count
    /// and combined size stop traversal. Use <see cref="OpenRead(int, CancellationToken)"/> or <see cref="ReadMembers"/> for the accepted payloads.</summary>
    public ArchiveTraversalResult Traverse(ArchiveTraversalOptions? options = null, CancellationToken cancellationToken = default) {
        ThrowIfDisposed();
        ArchiveTraversalOptions policy = options ?? new ArchiveTraversalOptions();
        int maxSelected = Math.Max(1, policy.MaxSelectedEntryCount);
        int maxDiagnostics = Math.Max(1, policy.MaxDiagnostics);
        int maxDepth = Math.Max(1, policy.MaxPathDepth);
        long? maxExpanded = policy.MaxExpandedBytes is { } expanded ? Math.Max(1, expanded) : null;
        long? maxEntry = policy.MaxEntryBytes is { } entryLimit ? Math.Max(1, entryLimit) : null;
        double? maxRatio = policy.MaxCompressionRatio is { } ratio ? ratio <= 0 ? 1 : ratio : null;
        cancellationToken.ThrowIfCancellationRequested();

        var accepted = new List<ArchiveEntry>(Math.Min(Entries.Count, maxSelected));
        var diagnostics = new List<ArchiveDiagnostic>();
        bool diagnosticsTruncated = false;
        void Report(ArchiveDiagnostic diagnostic) {
            if (diagnostics.Count < maxDiagnostics) diagnostics.Add(diagnostic);
            else if (!diagnosticsTruncated) {
                diagnostics[maxDiagnostics - 1] = new ArchiveDiagnostic("ARCHIVE_DIAGNOSTICS_OMITTED",
                    $"Further diagnostics were omitted after MaxDiagnostics ({maxDiagnostics}) was reached.");
                diagnosticsTruncated = true;
            }
        }
        void Warn(string code, string path, string message) => Report(new ArchiveDiagnostic(code, message, entryPath: path));

        IEnumerable<ArchiveEntry> ordered = policy.DeterministicOrder
            ? Entries.OrderBy(entry => entry.RawName, StringComparer.Ordinal).ThenBy(entry => entry.Ordinal)
            : Entries;
        long selectedBytes = 0;
        int visited = 0;
        foreach (ArchiveEntry entry in ordered) {
            cancellationToken.ThrowIfCancellationRequested();
            visited++;
            if (entry.IsAssociatedFile) continue;
            string path = entry.Path;
            if (entry.Diagnostic != null) { Report(entry.Diagnostic); continue; }
            // The archive's own root folder is not a member of it.
            if (path.Length == 0 && entry.IsDirectory) continue;
            if (path.Length == 0) { Warn("ARCHIVE_PATH_EMPTY", path, "Skipped entry because its path is empty."); continue; }
            bool isDirectory = entry.IsDirectory || path.EndsWith("/", StringComparison.Ordinal);
            if (isDirectory && !policy.IncludeDirectories) continue;
            if (!isDirectory && entry.Kind != ArchiveEntryKind.File) {
                Warn("ARCHIVE_MEMBER_KIND", path, $"Skipped entry because it is a {entry.Kind} member rather than a file."); continue;
            }
            if (OfficeArchiveSafety.IsUnsafePath(path)) {
                Warn("ARCHIVE_PATH_UNSAFE", path, "Skipped entry because path traversal or absolute path patterns were detected."); continue;
            }
            int depth = OfficeArchiveSafety.ComputeDepth(path, isDirectory);
            if (depth > maxDepth) {
                Warn("ARCHIVE_PATH_DEPTH", path, $"Skipped entry because depth {depth} exceeds MaxPathDepth ({maxDepth})."); continue;
            }
            if (policy.IncludeFile != null && !policy.IncludeFile(path)) continue;
            if (accepted.Count >= maxSelected) {
                Warn("ARCHIVE_SELECTION_COUNT", path, $"Stopped traversal because MaxSelectedEntryCount ({maxSelected}) was reached."); break;
            }
            if (!isDirectory) {
                long length = entry.Length;
                if (length < 0) { Warn("ARCHIVE_SIZE_INVALID", path, "Skipped entry because its declared size is negative."); continue; }
                if (maxEntry.HasValue && length > maxEntry.Value) {
                    Warn("ARCHIVE_ENTRY_SIZE", path, $"Skipped entry because its size {length} exceeds MaxEntryBytes ({maxEntry.Value})."); continue;
                }
                if (maxRatio.HasValue && ArchiveLimits.ExceedsCompressionRatio(entry, maxRatio.Value)) {
                    Warn("ARCHIVE_COMPRESSION_RATIO", path, "Skipped entry because its compression ratio exceeds MaxCompressionRatio ("
                        + maxRatio.Value.ToString(CultureInfo.InvariantCulture) + ")."); continue;
                }
                if (maxExpanded.HasValue && length > maxExpanded.Value - selectedBytes) {
                    Warn("ARCHIVE_SELECTION_SIZE", path, $"Stopped traversal because MaxExpandedBytes ({maxExpanded.Value}) would be exceeded."); break;
                }
                selectedBytes = checked(selectedBytes + length);
            }
            accepted.Add(entry);
        }
        return new ArchiveTraversalResult(accepted.AsReadOnly(), diagnostics.AsReadOnly(), selectedBytes, visited);
    }

    /// <summary>Reads every file member accepted by <paramref name="include"/> into memory, in source order.
    /// Directories and links are not returned. The selected member paths pass the same path, device-name, portable-segment
    /// and collision checks as extraction, so a returned path is a safe relative path. A member that cannot be read, an
    /// unsafe or colliding selected path, or any limit of this inspection fails the call without returning partial
    /// content. Files that the archive stores uncompressed can share one buffer when they make up at least half of it, so
    /// copy the bytes of a file that should outlive the others.</summary>
    /// <param name="include">Optional filter; null reads every file member.</param>
    /// <param name="cancellationToken">Cancellation for decoding and copying.</param>
    public IReadOnlyList<ArchiveEntryData> ReadFiles(Func<ArchiveEntry, bool>? include = null,
        CancellationToken cancellationToken = default) {
        try {
            ThrowIfDisposed();
            var ordinals = new List<int>(include == null ? Entries.Count : 0);
            var paths = new ArchivePaths(_limits, _limits.Metadata);
            // A filter may select little of a large archive.
            if (include == null || Entries.Count <= 65536) paths.Reserve(Entries.Count);
            foreach (ArchiveEntry entry in Entries) {
                if (entry.Kind != ArchiveEntryKind.File || entry.IsAssociatedFile || include != null && !include(entry)) continue;
                paths.Add(entry.Path);
                ordinals.Add(entry.Ordinal);
            }
            if (ordinals.Count == 0) return Array.Empty<ArchiveEntryData>();
            using ArchiveReadBatch batch = ReadMembers(ordinals, _limits.Expanded, cancellationToken: cancellationToken);
            var files = new ArchiveEntryData[batch.Members.Count];
            for (int index = 0; index < files.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                ArchiveReadMember member = batch.Members[index];
                if (member.Content is ArchiveMemberContent { Length: var held } owned && held == member.Entry.Length) {
                    // The batch is dropped here, so its arrays become the caller's.
                    files[index] = new ArchiveEntryData(member.Entry, owned.Bytes);
                    continue;
                }
                var bytes = new byte[checked((int)member.Entry.Length)];
                int offset = 0;
                while (offset < bytes.Length) {
                    int read = member.Content.Read(bytes, offset, bytes.Length - offset);
                    if (read <= 0) throw ArchiveCorruption.Create(Format.ToString(), offset, "the member's declared length");
                    offset += read;
                }
                files[index] = new ArchiveEntryData(member.Entry, bytes);
            }
            return files;
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }
}
