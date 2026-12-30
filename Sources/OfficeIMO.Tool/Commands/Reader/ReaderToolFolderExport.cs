using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Reader;

namespace OfficeIMO.Tool.Commands.Reader;

/// <summary>Reads a folder and writes each document as soon as it is read, so an interrupted run keeps what it finished.</summary>
internal static class ReaderToolFolderExport {
    private const string AlreadyExported = "already-exported";
    private const string NotStarted = "not-started";

    internal static async Task<int> RunAsync(
        ReaderToolArguments options,
        OfficeDocumentReader reader,
        string inputRoot,
        string outputRoot,
        string? assetsRoot,
        TextWriter standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken) {
        var discoveryOptions = new ReaderFolderOptions {
            Recurse = options.Recurse,
            MaxFiles = options.MaxFiles,
            MaxTotalBytes = options.MaxTotalBytes,
            SkipReparsePoints = true,
            DeterministicOrder = true
        };
        var items = new List<ReaderToolFolderItem>();
        var ready = new List<ReaderToolFolderWork>();
        var checkedFolders = new HashSet<string>(StringComparer.Ordinal);
        var plan = new ReaderToolOutputPlan("Multiple outputs target conflicting file paths: ");
        foreach (ReaderDocumentPathOutcome candidate in reader.EnumerateDocumentPathOutcomes(inputRoot, discoveryOptions, cancellationToken)) {
            string relative = Path.GetRelativePath(inputRoot, candidate.Path);
            var item = new ReaderToolFolderItem {
                Path = relative,
                Status = candidate.Status,
                LengthBytes = candidate.Length,
                Message = candidate.Message
            };
            items.Add(item);
            if (candidate.Status != ReaderDocumentPathOutcome.Ready) continue;

            string name = ReaderToolOutput.FolderRelativePath(inputRoot, candidate.Path);
            string outputPath = Path.Combine(outputRoot, ReaderToolOutput.OutputName(name, options.Format));
            string? assetsPath = assetsRoot == null ? null : Path.Combine(assetsRoot, name + ".assets");
            try {
                // Files in one folder share its place, so the folder is resolved once. Each file is checked again before it is written.
                foreach (string planned in new[] { outputPath, assetsPath }.OfType<string>()) {
                    string folder = Path.GetDirectoryName(planned)!;
                    if (checkedFolders.Contains(folder) && !IsLink(planned)) continue;
                    ReaderToolPathSafety.EnsureOutsideInput(inputRoot, planned);
                    checkedFolders.Add(folder);
                }
            } catch (ReaderToolOutputException error) {
                RecordOutputFailure(item, error);
                continue;
            }

            // Reserve an exclusive subtree even though sidecar names are known only after reading.
            plan.AddFileGroup(outputPath, assetsPath, error => RecordOutputFailure(item, error));
            ready.Add(new ReaderToolFolderWork(candidate.Path, outputPath, assetsPath, item));
        }
        plan.Validate(cancellationToken);
        PrepareOutputs(options, ready, outputRoot, assetsRoot, cancellationToken);

        ReaderToolFolderProgress? progress = options.ContinueOnError ? null : new ReaderToolFolderProgress(standardError);
        if (progress != null) {
            foreach (ReaderToolFolderItem item in items) progress.ReportDiscovery(item, options);
        }
        ReaderToolFolderWork[] pending = ready.Where(static work => work.Item.Status == ReaderDocumentPathOutcome.Ready).ToArray();
        // The state an interrupted run reports for files it did not reach.
        foreach (ReaderToolFolderWork work in pending) work.Item.Status = NotStarted;

        long? remainingBytes = options.MaxTotalBytes;
        try {
            await Parallel.ForEachAsync(pending, new ParallelOptions {
                MaxDegreeOfParallelism = remainingBytes.HasValue ? 1 : options.Concurrency,
                CancellationToken = cancellationToken
            }, async (work, token) => {
                await ExportAsync(work, token).ConfigureAwait(false);
                progress?.ReportExport(work.Item, options);
            }).ConfigureAwait(false);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            await ReportAsync().ConfigureAwait(false);
            await standardError.WriteLineAsync("Stopped after " + items.Count(static item => item.Status == "exported") + " of " + pending.Length +
                " document(s). Repeat the command with --skip-existing to read only the rest.").ConfigureAwait(false);
            throw;
        }
        await ReportAsync().ConfigureAwait(false);

        if (items.Any(static item => item.Status == "output-error")) return (int)OfficeImoToolExitCode.OutputFailed;
        bool succeeded = progress == null ? IsComplete(items) : !items.Any(static item => IsFailure(item.Status));
        return succeeded ? (int)OfficeImoToolExitCode.Success : (int)OfficeImoToolExitCode.OperationFailed;

        async Task ReportAsync() {
            if (progress != null) {
                progress.ReportTotals(items);
                return;
            }
            var report = new ReaderToolFolderReport { SourceRoot = inputRoot, Items = items };
            await standardOutput.WriteLineAsync(
                JsonSerializer.Serialize(report, ReaderToolFolderJsonContext.Default.ReaderToolFolderReport)).ConfigureAwait(false);
        }

        async Task ExportAsync(ReaderToolFolderWork work, CancellationToken token) {
            if (remainingBytes == 0 && work.Item.LengthBytes != 0) {
                work.Item.Status = ReaderDocumentPathOutcome.ByteLimit;
                work.Item.Message = "The folder byte budget was exhausted before this read.";
                return;
            }

            ReaderOptions readOptions = options.ContinueOnError ? ReaderOptions.CreateSafeIngestion() : new ReaderOptions();
            readOptions.MaxInputBytes = Math.Min(options.MaxInputBytes, remainingBytes ?? long.MaxValue);
            OfficeDocumentReadResult document;
            try {
                document = await reader.ReadDocumentAsync(work.SourcePath, readOptions, token).ConfigureAwait(false);
                if (remainingBytes.HasValue) {
                    if (document.Source.Length is not long length || length < 0 || length > remainingBytes.Value) {
                        throw new InvalidDataException("The read did not report a source length within the remaining folder byte budget.");
                    }
                    remainingBytes -= length;
                }
            } catch (Exception error) when (IsFileFailure(error, token)) {
                work.Item.Status = "read-error";
                work.Item.ErrorCode = error is OfficeLimitExceededException { Owner: OfficeLimitOwners.Reader or OfficeLimitOwners.ReaderAdmission }
                    ? "resource-limit" : reader.ClassifyReadError(error, work.SourcePath, readOptions);
                work.Item.Message = OfficeIMO.Workflows.WorkflowFailureText.Describe(error) ?? "The file could not be read (" + error.GetType().Name + ").";
                return;
            }

            work.Item.LengthBytes = document.Source.Length;
            work.Item.SourceHash = document.Source.SourceHash;
            work.Item.Extraction = ReaderToolExtraction.FromDocument(document);
            if (document.Diagnostics.Count > 0) {
                work.Item.DiagnosticCodes = document.Diagnostics.Select(static diagnostic => diagnostic.Code)
                    .Distinct(StringComparer.Ordinal).Take(20).ToArray();
            }
            string? assetsPath = document.Assets.Count > 0 ? work.AssetsPath : null;
            try {
                ReaderToolPathSafety.EnsureOutsideInput(inputRoot, work.OutputPath, assetsPath);
                ReaderToolOutput.PreparePrimaryOutput(work.OutputPath, options.Force);
                if (assetsPath != null) {
                    // The document is written last, so its presence marks a finished file. A rerun replaces assets left without one.
                    ReaderToolOutput.WriteAssets(document, assetsPath, options.Force || options.SkipExisting, token,
                        work.OutputPath, work.SourcePath);
                }
                await ReaderToolOutput.WriteFileAsync(work.OutputPath, ReaderToolOutput.FormatDocument(document, options.Format),
                    options.Force, token, _ => {
                        ReaderToolPathSafety.EnsureOutsideInput(inputRoot, work.OutputPath, assetsPath);
                        return ValueTask.CompletedTask;
                    }).ConfigureAwait(false);
                work.Item.OutputPath = Path.GetRelativePath(outputRoot, work.OutputPath);
                work.Item.Status = "exported";
            } catch (Exception error) when (IsFileFailure(error, token)) {
                RecordOutputFailure(work.Item, error);
            }
        }
    }

    // Everything that can refuse the run is checked before the first read, which may be hours before the last one.
    private static void PrepareOutputs(ReaderToolArguments options, IReadOnlyList<ReaderToolFolderWork> ready,
        string outputRoot, string? assetsRoot, CancellationToken cancellationToken) {
        if (File.Exists(outputRoot)) throw new ReaderToolOutputException("Output path '" + outputRoot + "' is a file.");
        try {
            Directory.CreateDirectory(outputRoot);
            if (assetsRoot != null) Directory.CreateDirectory(assetsRoot);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new ReaderToolOutputException("Could not create an output directory.", exception);
        }

        if (options.Force) return;
        int existing = 0;
        string? example = null;
        foreach (ReaderToolFolderWork work in ready) {
            cancellationToken.ThrowIfCancellationRequested();
            if (work.Item.Status != ReaderDocumentPathOutcome.Ready || !File.Exists(work.OutputPath)) continue;
            if (options.SkipExisting) {
                work.Item.Status = AlreadyExported;
                work.Item.OutputPath = Path.GetRelativePath(outputRoot, work.OutputPath);
            } else if (options.ContinueOnError) {
                RecordOutputFailure(work.Item, new ReaderToolOutputException(
                    "Output already exists. Use --skip-existing to keep it or --force to replace it: " + work.OutputPath));
            } else {
                existing++;
                example ??= work.OutputPath;
            }
        }
        if (existing > 0) {
            throw new ReaderToolOutputException(existing + " output file(s) already exist and nothing was read. " +
                "Use --skip-existing to read only the files without output or --force to replace them. First: " + example);
        }
    }

    private static bool IsLink(string path) {
        var entry = new FileInfo(path);
        return (int)entry.Attributes != -1 && (entry.Attributes & FileAttributes.ReparsePoint) != 0;
    }

    // Only a cancellation of the whole run stops it. A reader that gives up on its own has failed one file.
    private static bool IsFileFailure(Exception error, CancellationToken token) =>
        error is not OutOfMemoryException && !(error is OperationCanceledException && token.IsCancellationRequested);

    internal static bool IsFailure(string status) => status is "read-error" or "output-error" or ReaderDocumentPathOutcome.IoError;

    internal static bool IsComplete(IEnumerable<ReaderToolFolderItem> items) => items.All(static item =>
        item.Status == AlreadyExported || item.Status == "exported" && item.Extraction?.Status == "read");

    private static void RecordOutputFailure(ReaderToolFolderItem item, Exception error) {
        item.Status = "output-error";
        item.Message = error.Message;
    }

    private sealed record ReaderToolFolderWork(
        string SourcePath, string OutputPath, string? AssetsPath, ReaderToolFolderItem Item);
}

/// <summary>Tells a person at the terminal what failed or was left out, while the run is still going.</summary>
internal sealed class ReaderToolFolderProgress(TextWriter output) {
    private readonly object _gate = new();

    internal void ReportDiscovery(ReaderToolFolderItem item, ReaderToolArguments options) {
        switch (item.Status) {
            case ReaderDocumentPathOutcome.FileLimit:
                Write("Warning: --max-files " + options.MaxFiles + " was reached, so further files are left out. Raise it, or omit it to read them all.");
                break;
            case ReaderDocumentPathOutcome.ByteLimit or ReaderDocumentPathOutcome.Unmeasured:
                WriteByteLimit(item, options);
                break;
            case ReaderDocumentPathOutcome.IoError or "output-error":
                Write(item.Path + ": " + item.Message);
                break;
        }
    }

    internal void ReportExport(ReaderToolFolderItem item, ReaderToolArguments options) {
        if (item.Status == ReaderDocumentPathOutcome.ByteLimit) WriteByteLimit(item, options);
        else if (ReaderToolFolderExport.IsFailure(item.Status)) Write(item.Path + ": " + item.Message);
        else if (item.Extraction?.Status == "partial") {
            Write(item.Path + ": exported in part (" + string.Join(", ", item.DiagnosticCodes ?? Array.Empty<string>()) + "). Use --target json for details.");
        }
    }

    internal void ReportTotals(IReadOnlyCollection<ReaderToolFolderItem> items) {
        Write("Converted " + items.Count(static item => item.Status == "exported") + " document(s).");
        WriteCount(items.Count(static item => ReaderToolFolderExport.IsFailure(item.Status)), "failed");
        WriteCount(items.Count(static item => item.Status == "already-exported"), "already had output and were not read again");
        WriteCount(items.Count(static item => item.Status == ReaderDocumentPathOutcome.UnsupportedFormat), "were left out because the reader does not support their type");
        WriteCount(items.Count(static item => item.Status == ReaderDocumentPathOutcome.ReparsePoint), "were left out because they are links");
    }

    private void WriteByteLimit(ReaderToolFolderItem item, ReaderToolArguments options) =>
        Write("Warning: " + item.Path + " is left out because it does not fit what remains of --max-total-bytes " + options.MaxTotalBytes + ".");

    private void WriteCount(int count, string what) {
        if (count > 0) Write(count + " file(s) " + what + ".");
    }

    private void Write(string line) {
        lock (_gate) output.WriteLine(line);
    }
}

internal sealed class ReaderToolFolderReport {
    public string Schema => "officeimo.reader.folder-report.v1";
    public string SourceRoot { get; init; } = string.Empty;
    public bool IsComplete => ReaderToolFolderExport.IsComplete(Items);
    public IReadOnlyList<ReaderToolFolderItem> Items { get; init; } = Array.Empty<ReaderToolFolderItem>();
}

internal sealed class ReaderToolFolderItem {
    public string Path { get; init; } = string.Empty;
    public string Status { get; set; } = string.Empty;
    public long? LengthBytes { get; set; }
    public string? SourceHash { get; set; }
    public string? OutputPath { get; set; }
    public string? ErrorCode { get; set; }
    public string? Message { get; set; }
    public IReadOnlyList<string>? DiagnosticCodes { get; set; }
    public ReaderToolExtraction? Extraction { get; set; }
}

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(ReaderToolFolderReport))]
internal sealed partial class ReaderToolFolderJsonContext : JsonSerializerContext;
