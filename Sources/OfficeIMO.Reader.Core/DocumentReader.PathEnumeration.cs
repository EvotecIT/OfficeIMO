namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    internal static IEnumerable<string> EnumerateDocumentPaths(
        IEnumerable<string> paths,
        ReaderFolderOptions? folderOptions,
        CancellationToken cancellationToken) {
        foreach (ReaderDocumentPathOutcome outcome in EnumerateDocumentPathOutcomes(paths, folderOptions, false, cancellationToken)) {
            if (outcome.Status == ReaderDocumentPathOutcome.Ready) yield return outcome.Path;
        }
    }

    internal static IEnumerable<ReaderDocumentPathOutcome> EnumerateDocumentPathOutcomes(
        IEnumerable<string> paths,
        ReaderFolderOptions? folderOptions,
        bool includeSkipped,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(paths);
        ReaderFolderOptions effectiveFolder = NormalizeFolderOptions(folderOptions);
        HashSet<string> allowedExtensions = NormalizeExtensions(effectiveFolder.Extensions);
        long totalBytes = 0L;

        foreach (string path in paths) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(path)) {
                throw new ArgumentException("Paths cannot contain null or empty values.", nameof(paths));
            }

            if (!Directory.Exists(path)) {
                yield return new ReaderDocumentPathOutcome(path, ReaderDocumentPathOutcome.Ready);
                continue;
            }

            bool explicitBundle = IsRegisteredDirectoryBundle(path);
            int filesEnumerated = 0;
            IEnumerable<ReaderDocumentPathOutcome> entries = EnumerateFolderEntries(path, effectiveFolder, includeSkipped, cancellationToken);
            if (!includeSkipped) entries = CheckTraversalFirst(entries.Where(entry => IsSelected(entry.Path)), effectiveFolder);
            foreach (ReaderDocumentPathOutcome entry in entries) {
                cancellationToken.ThrowIfCancellationRequested();
                if (entry.Status != ReaderDocumentPathOutcome.Ready) {
                    if (includeSkipped) yield return entry;
                    continue;
                }

                string file = entry.Path;
                if (!includeSkipped && filesEnumerated >= effectiveFolder.MaxFiles) break;

                if (!IsSelected(file)) {
                    if (includeSkipped) yield return new ReaderDocumentPathOutcome(file, ReaderDocumentPathOutcome.UnsupportedFormat);
                    continue;
                }

                if (filesEnumerated >= effectiveFolder.MaxFiles) {
                    if (includeSkipped) {
                        yield return new ReaderDocumentPathOutcome(path, ReaderDocumentPathOutcome.FileLimit,
                            message: $"Folder discovery reached MaxFiles ({effectiveFolder.MaxFiles}). Further entries were not selected.");
                    }
                    break;
                }

                long? length = null;
                if (effectiveFolder.MaxTotalBytes is long maximum) {
                    long remaining = maximum - totalBytes;
                    if (!TryGetKnownDocumentLength(file, remaining, cancellationToken, out long fileLength)) {
                        if (includeSkipped) {
                            yield return new ReaderDocumentPathOutcome(file, ReaderDocumentPathOutcome.Unmeasured,
                                message: "The source could not be measured within the remaining folder byte allowance.");
                        }
                        continue;
                    }
                    if (fileLength > remaining) {
                        if (includeSkipped) yield return new ReaderDocumentPathOutcome(file, ReaderDocumentPathOutcome.ByteLimit, fileLength);
                        continue;
                    }
                    length = fileLength;
                    totalBytes += fileLength;
                } else if (includeSkipped && !(Directory.Exists(file) && IsRegisteredDirectoryBundle(file))) {
                    if (!TryGetKnownFileLength(file, out long fileLength)) {
                        yield return new ReaderDocumentPathOutcome(file, ReaderDocumentPathOutcome.IoError, message: "Could not read the file length.");
                        continue;
                    }
                    length = fileLength;
                }

                filesEnumerated++;
                yield return new ReaderDocumentPathOutcome(file, ReaderDocumentPathOutcome.Ready, length);
            }

            bool IsSelected(string file) => explicitBundle || allowedExtensions.Contains(GetRoutingExtension(file)) ||
                string.Equals(Path.GetFileName(file), "winmail.dat", StringComparison.OrdinalIgnoreCase);
        }
    }

    private static bool TryGetKnownDocumentLength(string path, long maximumBytes,
        CancellationToken cancellationToken, out long length) {
        if (Directory.Exists(path) && IsRegisteredDirectoryBundle(path)) {
            length = 0;
            if (maximumBytes <= 0) return false;
            try {
                OfficeDocumentReadResult result = ReadDirectoryBundle(path,
                    ApplyFolderInputBudget(new ReaderOptions { ComputeHashes = false }, maximumBytes), cancellationToken);
                if (result.Source.Length is not long measuredLength) return false;
                length = measuredLength;
                return true;
            } catch (Exception exception) when (exception is not OperationCanceledException
                && exception is not OutOfMemoryException && !ReaderLimit.EndsOperation(exception)) {
                return false;
            }
        }
        return TryGetKnownFileLength(path, out length);
    }

    internal static bool TryGetKnownFileLength(string path, out long length) {
        try {
            length = new FileInfo(path).Length;
            return length >= 0L;
        } catch {
            length = 0L;
            return false;
        }
    }
}
