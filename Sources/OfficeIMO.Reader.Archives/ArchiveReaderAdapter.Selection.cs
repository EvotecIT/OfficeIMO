using OfficeIMO.Archives;

namespace OfficeIMO.Reader.Archives;

internal static partial class ArchiveReaderAdapter {
    private static string ArchiveFileName(string archivePath) =>
        Path.GetFileName(archivePath.Replace('\\', '/').Split(new[] { "::" }, StringSplitOptions.None).Last());

    private static T[] SelectMembers<T>(IEnumerable<T> source, Func<T, string> name, string archivePath,
        SelectionWarnings warnings, ReadContext context) {
        int limit = Math.Max(1, context.Traversal.MaxSelectedEntryCount);
        int depthLimit = Math.Max(1, context.Traversal.MaxPathDepth);
        var selected = new List<T>();
        if (context.Traversal.DeterministicOrder) source = source.OrderBy(name, StringComparer.Ordinal);
        foreach (T entry in source) {
            context.Token.ThrowIfCancellationRequested();
            string path = name(entry);
            if (string.IsNullOrEmpty(path) || ArchiveInspection.IsUnsafePath(path)) {
                warnings.Add(path, "Skipped archive entry because its relative path is unsafe.", context);
                continue;
            }
            int depth = 1 + path.Count(character => character == '/');
            if (depth > depthLimit) {
                warnings.Add(path, $"Skipped archive entry because depth {depth} exceeds MaxPathDepth ({depthLimit}).", context);
                continue;
            }
            // The same order as ZIP traversal: the caller's filter runs before members count toward the selection limit.
            if (context.Traversal.IncludeFile is { } include && !include(path)) continue;
            if (!SelectMember(archivePath, path, context)) continue;
            if (selected.Count >= limit) {
                warnings.Add(path, $"Stopped archive traversal because MaxSelectedEntryCount ({limit}) was reached.", context);
                break;
            }
            selected.Add(entry);
        }
        return selected.ToArray();
    }

    private static bool SelectMember(string archivePath, string path, ReadContext context) {
        if (IsNamedNestedArchive(path, context.Archive) || ShouldAttemptRead(path)
            || context.ReaderOptions.DetectionMode == ReaderDetectionMode.PreferContent) return true;
        context.ReportSkippedMember(archivePath, path, "Skipped archive entry because its name is unsupported by the configured Reader.");
        return false;
    }

    private sealed class SelectionWarnings {
        private readonly List<(string Member, string Message)> _items = new();
        private bool _truncated;

        internal void Add(string path, string message, ReadContext context) {
            int limit = Math.Max(1, context.Traversal.MaxWarnings);
            if (_items.Count < limit) _items.Add((path, message));
            else if (!_truncated) {
                _items[limit - 1] = (string.Empty,
                    $"Further archive entry warnings were omitted after MaxWarnings ({limit}) was reached.");
                _truncated = true;
            }
        }

        internal IEnumerable<ReaderChunk> Chunks(string archivePath, ReadContext context) {
            foreach (var (member, message) in _items) {
                context.Token.ThrowIfCancellationRequested();
                yield return BuildWarningChunk(context.Source, archivePath, member, context.Warnings.Next(),
                    message, context.ReaderOptions.ComputeHashes);
            }
        }
    }

    /// <summary>Returns false for a member <see cref="EmitMember"/> will skip with a warning before reading it; otherwise
    /// reserves Reader capacity for it.</summary>
    private static bool Admit(string path, long length, int nestedDepth, ReadContext context) {
        if (!CanReadMember(path, length, nestedDepth, context)) return false;
        ReaderNestedContent.ReserveDecodedInput(length);
        return true;
    }

    private static bool CanReadMember(string path, long length, int nestedDepth, ReadContext context) {
        ReaderOptions readerOptions = context.ReaderOptions;
        ReaderArchiveOptions archive = context.Archive;
        if (readerOptions.MaxInputBytes.HasValue && length > readerOptions.MaxInputBytes.Value || length > int.MaxValue) return false;
        if (IsNamedNestedArchive(path, archive))
            return archive.ReadNestedArchives && nestedDepth < archive.MaxNestedDepth
                && (!archive.MaxNestedArchiveBytes.HasValue || length <= archive.MaxNestedArchiveBytes.Value);
        return true;
    }

    private static byte[] Admitted(byte[]? data, string path) {
        if (data == null) throw new InvalidOperationException("Archive member '" + path + "' was not admitted.");
        ReaderNestedContent.MarkReservedPayload(data);
        return data;
    }
}
