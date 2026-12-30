namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    public static IEnumerable<ReaderChunk> Read(
        string path,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) return ReadDirectoryBundle(path, options, cancellationToken).Chunks;
        ValidateFilePath(path);
        ReaderOptions effective = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(effective);
        EnforceFileSize(path, ResolveInitialMaxInputBytes(path, effective));
        if (!TryResolvePathHandler(
                path,
                effective,
                cancellationToken,
                out ReaderHandlerDescriptor handler,
                out ReaderDetectionResult detection)) {
            throw CreateUnsupportedInputException(path, detection);
        }

        return ReadResolvedPath(path, effective, handler, cancellationToken);
    }

    private static ReaderChunk[] ReadResolvedPath(
        string path,
        ReaderOptions effective,
        ReaderHandlerDescriptor handler,
        CancellationToken cancellationToken) =>
        ReadResolvedPath(path, effective, handler, cancellationToken, out _);

    private static ReaderChunk[] ReadResolvedPath(
        string path,
        ReaderOptions effective,
        ReaderHandlerDescriptor handler,
        CancellationToken cancellationToken,
        out ReaderSource source) {
        source = ReaderSource.FromPath(path, ShouldComputeSourceHash(handler, effective), cancellationToken, reuseHash: false);
        IEnumerable<ReaderChunk> chunks;
        if (handler.ReadPath != null) {
            chunks = handler.ReadPath(path, effective, cancellationToken)
                ?? throw new InvalidOperationException($"Reader handler '{handler.Id}' returned null chunks.");
        } else if (handler.ReadDocumentPath != null) {
            OfficeDocumentReadResult result = ValidateDocumentResult(
                handler.ReadDocumentPath(path, effective, cancellationToken), handler.Id);
            chunks = ReaderReadScope.Complete(result).Chunks ?? Array.Empty<ReaderChunk>();
        } else if (handler.ReadDocumentPathAsync != null) {
            throw CreateAsyncOnlyHandlerException(handler.Id, "path");
        } else if (handler.SupportsStreamInput) {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            ReaderChunk[] streamed = ReadResolvedStream(stream, path, effective, handler, cancellationToken, out _, source);
            ValidateUnchangedPathSource(source, cancellationToken);
            return streamed;
        } else {
            throw new NotSupportedException($"Reader handler '{handler.Id}' does not support path input.");
        }

        ReaderSource chunkSource = source;
        ReaderChunk[] resultChunks = chunks.Select(chunk => chunkSource.Enrich(chunk, effective.ComputeHashes)).ToArray();
        ValidateUnchangedPathSource(source, cancellationToken);
        return resultChunks;
    }

    public static IEnumerable<ReaderChunk> ReadFolder(
        string folderPath,
        ReaderFolderOptions? folderOptions = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ReadFolder(folderPath, folderOptions, options, onProgress: null, cancellationToken);

    public static IEnumerable<ReaderChunk> ReadFolder(
        string folderPath,
        ReaderFolderOptions? folderOptions,
        ReaderOptions? options,
        Action<ReaderProgress>? onProgress,
        CancellationToken cancellationToken = default,
        Func<string, ReaderOptions?, CancellationToken, OfficeDocumentReadResult>? read = null) {
        foreach (ReaderSourceDocument document in ReadFolderDocumentsCore(
                     folderPath, folderOptions, options, includeSkippedWarningChunks: true,
                     onProgress, cancellationToken, read)) {
            foreach (ReaderChunk chunk in document.Chunks) yield return chunk;
        }
    }

    public static IEnumerable<ReaderSourceDocument> ReadFolderDocuments(
        string folderPath,
        ReaderFolderOptions? folderOptions = null,
        ReaderOptions? options = null,
        Action<ReaderProgress>? onProgress = null,
        CancellationToken cancellationToken = default,
        Func<string, ReaderOptions?, CancellationToken, OfficeDocumentReadResult>? read = null) =>
        ReadFolderDocumentsCore(folderPath, folderOptions, options,
            includeSkippedWarningChunks: false, onProgress, cancellationToken, read);

    public static ReaderIngestResult ReadFolderDetailed(
        string folderPath,
        ReaderFolderOptions? folderOptions = null,
        ReaderOptions? options = null,
        bool includeChunks = true,
        Action<ReaderProgress>? onProgress = null,
        CancellationToken cancellationToken = default,
        Func<string, ReaderOptions?, CancellationToken, OfficeDocumentReadResult>? read = null) {
        var files = new List<ReaderIngestFileResult>();
        List<ReaderChunk>? chunks = includeChunks ? new List<ReaderChunk>() : null;
        var warnings = new List<string>();
        int filesParsed = 0;
        int filesSkipped = 0;
        long bytesRead = 0;
        int chunksProduced = 0;
        foreach (ReaderSourceDocument document in ReadFolderDocumentsCore(
                     folderPath, folderOptions, options, includeSkippedWarningChunks: true,
                     onProgress, cancellationToken, read)) {
            files.Add(new ReaderIngestFileResult {
                Path = document.Path,
                SourceId = document.SourceId,
                SourceHash = document.SourceHash,
                SourceLastWriteUtc = document.SourceLastWriteUtc,
                SourceLength = document.SourceLength,
                Parsed = document.Parsed,
                ChunksProduced = document.ChunksProduced,
                Warnings = document.Warnings,
                ErrorCode = document.ErrorCode
            });
            if (document.Parsed) {
                filesParsed++;
                bytesRead = checked(bytesRead + (document.SourceLength ?? 0));
            } else {
                filesSkipped++;
            }
            chunksProduced = checked(chunksProduced + document.ChunksProduced);
            if (chunks != null) chunks.AddRange(document.Chunks);
            if (document.Warnings != null) {
                foreach (string warning in document.Warnings) AddWarning(warnings, warning);
            }
        }
        return new ReaderIngestResult {
            Files = files.ToArray(),
            Chunks = chunks == null ? Array.Empty<ReaderChunk>() : chunks.ToArray(),
            FilesScanned = files.Count,
            FilesParsed = filesParsed,
            FilesSkipped = filesSkipped,
            BytesRead = bytesRead,
            ChunksProduced = chunksProduced,
            Warnings = warnings.Count == 0 ? null : warnings.ToArray()
        };
    }

    public static ReaderPathDocumentResult ReadPathDocumentsDetailed(
        string path,
        ReaderFolderOptions? folderOptions = null,
        ReaderOptions? options = null,
        bool includeDocumentChunks = true,
        int? maxReturnedChunks = null,
        Action<ReaderProgress>? onProgress = null,
        CancellationToken cancellationToken = default,
        Func<string, ReaderOptions?, CancellationToken, OfficeDocumentReadResult>? read = null) {
        ArgumentNullException.ThrowIfNull(path);
        ReaderSourceDocument[] documents = Directory.Exists(path) && !IsRegisteredDirectoryBundle(path)
            ? ReadFolderDocumentsCore(path, folderOptions, options,
                includeSkippedWarningChunks: true, onProgress, cancellationToken, read).ToArray()
            : new[] { ReadSingleDocument(path, options, cancellationToken, read) };

        int remaining = Math.Max(0, maxReturnedChunks ?? int.MaxValue);
        bool truncated = false;
        const string truncationWarning = "Returned chunks were truncated because MaxReturnedChunks was reached.";
        var shaped = new List<ReaderSourceDocument>(documents.Length);
        foreach (ReaderSourceDocument document in documents) {
            IReadOnlyList<ReaderChunk> chunks = Array.Empty<ReaderChunk>();
            bool documentTruncated = false;
            if (includeDocumentChunks && remaining > 0) {
                int take = Math.Min(remaining, document.Chunks.Count);
                chunks = document.Chunks.Take(take).ToArray();
                remaining -= take;
                documentTruncated = take < document.Chunks.Count;
                truncated |= documentTruncated;
            } else if (includeDocumentChunks && document.Chunks.Count > 0) {
                documentTruncated = true;
                truncated = true;
            }
            shaped.Add(CloneSourceDocument(document, chunks,
                documentTruncated ? truncationWarning : null));
        }

        ReaderChunk[] returned = shaped.SelectMany(static document => document.Chunks).ToArray();
        return new ReaderPathDocumentResult {
            Files = documents.Select(static document => document.Path).ToArray(),
            Documents = shaped,
            FilesScanned = documents.Length,
            FilesParsed = documents.Count(static document => document.Parsed),
            FilesSkipped = documents.Count(static document => !document.Parsed),
            BytesRead = documents.Where(static document => document.Parsed).Sum(static document => document.SourceLength ?? 0),
            ChunksProduced = documents.Sum(static document => document.ChunksProduced),
            ChunksReturned = returned.Length,
            TokenEstimateReturned = returned.Sum(static chunk => chunk.TokenEstimate ?? ReaderSource.EstimateTokens(chunk.Text)),
            Truncated = truncated,
            Warnings = MergeWarnings(shaped)
        };
    }

    private static IEnumerable<ReaderSourceDocument> ReadFolderDocumentsCore(
        string folderPath,
        ReaderFolderOptions? folderOptions,
        ReaderOptions? options,
        bool includeSkippedWarningChunks,
        Action<ReaderProgress>? onProgress,
        CancellationToken cancellationToken,
        Func<string, ReaderOptions?, CancellationToken, OfficeDocumentReadResult>? read = null) {
        ArgumentNullException.ThrowIfNull(folderPath);
        if (!Directory.Exists(folderPath)) throw new DirectoryNotFoundException($"Directory '{folderPath}' does not exist.");
        ReaderFolderOptions effectiveFolder = NormalizeFolderOptions(folderOptions);
        HashSet<string> allowedExtensions = NormalizeExtensions(effectiveFolder.Extensions);
        var state = new FolderIngestState();
        string? limitWarning = null;
        using IEnumerator<string> files = EnumerateFilesSafeDeterministic(folderPath, effectiveFolder, cancellationToken)
            .Where(file => allowedExtensions.Contains(GetRoutingExtension(file)) ||
                string.Equals(Path.GetFileName(file), "winmail.dat", StringComparison.OrdinalIgnoreCase)).GetEnumerator();
        while (state.FilesScanned < effectiveFolder.MaxFiles && files.MoveNext()) {
            string file = files.Current;
            cancellationToken.ThrowIfCancellationRequested();
            state.FilesScanned++;
            ReaderSource source = ReaderSource.FromPath(file, computeHash: false, cancellationToken);
            NotifyProgress(onProgress, ReaderProgressEventKind.FileStarted, state, source, null, null);
            ReaderSourceDocument document;
            long remainingBytes = effectiveFolder.MaxTotalBytes.HasValue
                ? Math.Max(0, effectiveFolder.MaxTotalBytes.Value - state.BytesRead)
                : long.MaxValue;
            if (effectiveFolder.MaxTotalBytes.HasValue &&
                source.Length.HasValue && source.Length.Value > remainingBytes) {
                document = BuildSourceDocument(source, false, null,
                    new[] { "Skipped before parsing because MaxTotalBytes would be exceeded." });
            } else {
                ReaderOptions readOptions = effectiveFolder.MaxTotalBytes.HasValue
                    ? ApplyFolderInputBudget(options, remainingBytes) : NormalizeOptions(options);
                document = remainingBytes == 0
                    ? BuildSourceDocument(source, false, null, new[] { "Skipped before parsing because MaxTotalBytes is exhausted." })
                    : ReadSingleDocument(file, readOptions, cancellationToken, read);
                if (document.Parsed && effectiveFolder.MaxTotalBytes.HasValue &&
                    (document.SourceLength ?? 0) > remainingBytes) {
                    document = BuildSourceDocument(source, false, null,
                        new[] { "Skipped because MaxTotalBytes would be exceeded." });
                }
            }
            if (!document.Parsed && includeSkippedWarningChunks) {
                string warning = document.Warnings?.FirstOrDefault() ?? "Skipped file because it could not be read.";
                ReaderChunk warningChunk = source.Enrich(BuildFolderWarningChunk(file, 0, warning), computeHashes: false);
                string? errorCode = document.ErrorCode;
                document = BuildSourceDocument(source, false, new[] { warningChunk }, document.Warnings);
                document.ErrorCode = errorCode;
            }
            // Only a file that exists beyond the limit makes the read incomplete. The last document read carries the
            // warning, so consumers of documents, of chunks and of the summary all receive it.
            if (state.FilesScanned == effectiveFolder.MaxFiles) {
                limitWarning = FindFolderLimitWarning(files, effectiveFolder);
                if (limitWarning != null) {
                    AddDocumentWarning(document, limitWarning);
                    if (includeSkippedWarningChunks && document.Chunks.Count == 0) {
                        document.Chunks = new[] { source.Enrich(BuildFolderWarningChunk(file, 0, limitWarning), computeHashes: false) };
                        document.ChunksProduced = 1;
                    }
                }
            }
            if (document.Parsed) {
                state.FilesParsed++;
                state.BytesRead += document.SourceLength ?? 0;
                state.ChunksProduced += document.ChunksProduced;
                NotifyProgress(onProgress, ReaderProgressEventKind.FileCompleted, state, source, null, document.ChunksProduced);
            } else {
                state.FilesSkipped++;
                state.ChunksProduced += document.ChunksProduced;
                NotifyProgress(onProgress, ReaderProgressEventKind.FileSkipped, state, source,
                    document.Warnings?.FirstOrDefault(), document.ChunksProduced);
            }
            yield return document;
        }
        NotifyProgress(onProgress, ReaderProgressEventKind.Completed, state, null, limitWarning, null);
    }

    private static string? FindFolderLimitWarning(IEnumerator<string> files, ReaderFolderOptions options) {
        try {
            return files.MoveNext()
                ? $"The folder read stopped at MaxFiles ({options.MaxFiles}). Further files were not read. Raise MaxFiles to read them."
                : null;
        } catch (OfficeLimitExceededException exception) when (exception.LimitName == nameof(ReaderFolderOptions.MaxTraversalEntries)) {
            // The requested files were read. Looking for one more must not turn that into a failure.
            return $"The search for files beyond the {options.MaxFiles} read stopped at MaxTraversalEntries ({options.MaxTraversalEntries}). The folder may hold further files. Raise MaxTraversalEntries to include them.";
        }
    }

    private static void AddDocumentWarning(ReaderSourceDocument document, string warning) {
        document.Warnings = (document.Warnings ?? Array.Empty<string>()).Append(warning).ToArray();
        if (document.Chunks.Count > 0) {
            ReaderChunk last = document.Chunks[document.Chunks.Count - 1];
            last.Warnings = (last.Warnings ?? Array.Empty<string>()).Append(warning).ToArray();
        }
    }

    private static ReaderSourceDocument ReadSingleDocument(string path, ReaderOptions? options, CancellationToken cancellationToken,
        Func<string, ReaderOptions?, CancellationToken, OfficeDocumentReadResult>? read = null) {
        ReaderSource source = ReaderSource.FromPath(path, computeHash: false, cancellationToken);
        try {
            OfficeDocumentReadResult result = read == null
                ? ReadDocument(path, options, cancellationToken)
                : read(path, options, cancellationToken);
            source.SourceHash = result.Source.SourceHash;
            source.Length ??= result.Source.Length;
            source.LastWriteUtc ??= result.Source.LastWriteUtc;
            return BuildSourceDocument(source, true, result.Chunks, null);
        } catch (OperationCanceledException) {
            throw;
        } catch (OfficeLimitExceededException limitException) when (ReaderLimit.IsTerminal(limitException)) {
            throw;
        } catch (Exception exception) {
            string warning = $"Skipped file due read error: {exception.GetType().Name}. {exception.Message}";
            ReaderSourceDocument skipped = BuildSourceDocument(source, false, null, new[] { warning });
            skipped.ErrorCode = ClassifyReadError(exception, path, options);
            return skipped;
        }
    }

    private static IEnumerable<string> EnumerateFilesSafeDeterministic(
        string folderPath, ReaderFolderOptions options, CancellationToken cancellationToken) {
        foreach (ReaderDocumentPathOutcome entry in EnumerateFolderEntries(folderPath, options, false, cancellationToken)) {
            yield return entry.Path;
        }
    }

    private static IEnumerable<ReaderDocumentPathOutcome> EnumerateFolderEntries(
        string folderPath, ReaderFolderOptions options, bool includeSkipped, CancellationToken cancellationToken) {
        if (IsRegisteredDirectoryBundle(folderPath)) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return new ReaderDocumentPathOutcome(NormalizeDirectoryPackagePath(folderPath), ReaderDocumentPathOutcome.Ready);
            yield break;
        }
        var directories = new Queue<string>();
        int entriesInspected = 0;
        directories.Enqueue(folderPath);
        while (directories.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            string directory = directories.Dequeue();
            var entries = new List<string>();
            string? scanError = null;
            bool traversalLimitReached = false;
            try {
                foreach (string entry in Directory.EnumerateFileSystemEntries(directory)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    entriesInspected++;
                    if (entriesInspected > options.MaxTraversalEntries) {
                        traversalLimitReached = true;
                        break;
                    }
                    entries.Add(entry);
                }
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or System.Security.SecurityException) {
                scanError = exception.Message;
            }
            string? limitMessage = traversalLimitReached
                ? $"Folder traversal exceeds MaxTraversalEntries ({options.MaxTraversalEntries})."
                : null;
            if (!includeSkipped) {
                if (limitMessage != null) throw ReaderLimit.Document("MaxTraversalEntries", options.MaxTraversalEntries, limitMessage);
                if (scanError != null) continue;
            }
            if (options.DeterministicOrder) entries.Sort(StringComparer.Ordinal);
            foreach (string entry in entries) {
                FileAttributes? attributes = null;
                string? attributeError = null;
                try {
                    attributes = File.GetAttributes(entry);
                } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or System.Security.SecurityException) {
                    attributeError = exception.Message;
                }
                if (!attributes.HasValue) {
                    if (includeSkipped) yield return new ReaderDocumentPathOutcome(entry, ReaderDocumentPathOutcome.IoError, message: attributeError);
                    continue;
                }
                if (options.SkipReparsePoints && (attributes.Value & FileAttributes.ReparsePoint) != 0) {
                    if (includeSkipped) yield return new ReaderDocumentPathOutcome(entry, ReaderDocumentPathOutcome.ReparsePoint);
                    continue;
                }
                if ((attributes.Value & FileAttributes.Directory) != 0 && !IsRegisteredDirectoryBundle(entry)) {
                    if (options.Recurse) directories.Enqueue(entry);
                } else {
                    yield return new ReaderDocumentPathOutcome(entry, ReaderDocumentPathOutcome.Ready);
                }
            }
            if (scanError != null) yield return new ReaderDocumentPathOutcome(directory, ReaderDocumentPathOutcome.IoError, message: scanError);
            if (limitMessage != null) {
                yield return new ReaderDocumentPathOutcome(directory, ReaderDocumentPathOutcome.TraversalLimit, message: limitMessage);
                yield break;
            }
        }
    }

    private static ReaderSourceDocument CloneSourceDocument(
        ReaderSourceDocument source, IReadOnlyList<ReaderChunk> chunks, string? warning = null) => new ReaderSourceDocument {
        Path = source.Path,
        SourceId = source.SourceId,
        SourceHash = source.SourceHash,
        SourceLastWriteUtc = source.SourceLastWriteUtc,
        SourceLength = source.SourceLength,
        Parsed = source.Parsed,
        ChunksProduced = source.ChunksProduced,
        TokenEstimateTotal = source.TokenEstimateTotal,
        Warnings = string.IsNullOrWhiteSpace(warning)
            ? source.Warnings
            : (source.Warnings ?? Array.Empty<string>()).Concat(new[] { warning! }).Distinct(StringComparer.Ordinal).ToArray(),
        ErrorCode = source.ErrorCode,
        Chunks = chunks
    };

    private static IReadOnlyList<string>? MergeWarnings(IEnumerable<ReaderSourceDocument> documents) {
        string[] warnings = documents.SelectMany(static document => document.Warnings ?? Array.Empty<string>())
            .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        return warnings.Length == 0 ? null : warnings;
    }

    private static void NotifyProgress(Action<ReaderProgress>? callback, ReaderProgressEventKind kind, FolderIngestState state, ReaderSource? source, string? message, int? fileChunks) {
        callback?.Invoke(new ReaderProgress {
            Kind = kind,
            Path = source?.Path,
            SourceId = source?.SourceId,
            SourceHash = source?.SourceHash,
            FilesScanned = state.FilesScanned,
            FilesParsed = state.FilesParsed,
            FilesSkipped = state.FilesSkipped,
            BytesRead = state.BytesRead,
            ChunksProduced = state.ChunksProduced,
            Message = message,
            CurrentFileBytes = source?.Length,
            CurrentFileChunks = fileChunks,
            CurrentFileLastWriteUtc = source?.LastWriteUtc
        });
    }
}
