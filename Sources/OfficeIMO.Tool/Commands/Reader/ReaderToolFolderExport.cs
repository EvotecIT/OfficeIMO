using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Reader;

namespace OfficeIMO.Tool.Commands.Reader;

/// <summary>Publishes each admitted document without retaining rich results for the whole folder.</summary>
internal static class ReaderToolFolderExport {
    internal static async Task<int> RunAsync(
        ReaderToolArguments options,
        OfficeDocumentReader reader,
        string inputRoot,
        string outputRoot,
        string? assetsRoot,
        TextWriter standardOutput,
        CancellationToken cancellationToken) {
        var discoveryOptions = new ReaderFolderOptions {
            Recurse = options.Recurse,
            MaxFiles = options.MaxFiles,
            MaxTraversalEntries = Math.Max(10_000, options.MaxFiles),
            MaxTotalBytes = options.MaxTotalBytes,
            SkipReparsePoints = true,
            DeterministicOrder = true
        };
        var items = new List<ReaderToolFolderItem>();
        var ready = new List<ReaderToolFolderWork>();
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
                ReaderToolPathSafety.EnsureOutsideInput(inputRoot, outputPath, assetsPath);
            } catch (ReaderToolOutputException error) {
                RecordOutputFailure(item, error);
                continue;
            }

            // Reserve an exclusive subtree even though sidecar names are known only after reading.
            plan.AddFileGroup(outputPath, assetsPath, error => RecordOutputFailure(item, error));
            ready.Add(new ReaderToolFolderWork(candidate.Path, outputPath, assetsPath, item));
        }
        plan.Validate(cancellationToken);

        long? remainingBytes = options.MaxTotalBytes;
        await Parallel.ForEachAsync(ready.Where(static work => work.Item.Status == ReaderDocumentPathOutcome.Ready), new ParallelOptions {
            MaxDegreeOfParallelism = remainingBytes.HasValue ? 1 : options.Concurrency,
            CancellationToken = cancellationToken
        }, async (work, token) => {
            if (remainingBytes == 0 && work.Item.LengthBytes != 0) {
                work.Item.Status = ReaderDocumentPathOutcome.ByteLimit;
                work.Item.Message = "The folder byte budget was exhausted before this read.";
                return;
            }

            var readOptions = ReaderOptions.CreateSafeIngestion();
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
            } catch (Exception error) when (error is not (OperationCanceledException or OutOfMemoryException)) {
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
                    ReaderToolOutput.PrepareAssetsOutput(document, assetsPath, options.Force,
                        work.OutputPath, work.SourcePath, token);
                }
                await ReaderToolOutput.WriteFileAsync(work.OutputPath, ReaderToolOutput.FormatDocument(document, options.Format),
                    options.Force, token, _ => {
                        ReaderToolPathSafety.EnsureOutsideInput(inputRoot, work.OutputPath, assetsPath);
                        return ValueTask.CompletedTask;
                    }).ConfigureAwait(false);
                work.Item.OutputPath = Path.GetRelativePath(outputRoot, work.OutputPath);
                if (assetsPath != null) {
                    ReaderToolPathSafety.EnsureOutsideInput(inputRoot, assetsPath);
                    ReaderToolOutput.WriteAssets(document, assetsPath, options.Force, token,
                        work.OutputPath, work.SourcePath);
                }
                work.Item.Status = "exported";
            } catch (ReaderToolOutputException error) {
                RecordOutputFailure(work.Item, error);
            }
        }).ConfigureAwait(false);

        var report = new ReaderToolFolderReport { SourceRoot = inputRoot, Items = items };
        await standardOutput.WriteLineAsync(
            JsonSerializer.Serialize(report, ReaderToolFolderJsonContext.Default.ReaderToolFolderReport)).ConfigureAwait(false);
        if (items.Any(static item => item.Status == "output-error")) return (int)OfficeImoToolExitCode.OutputFailed;
        return report.IsComplete ? (int)OfficeImoToolExitCode.Success : (int)OfficeImoToolExitCode.OperationFailed;
    }

    private static void RecordOutputFailure(ReaderToolFolderItem item, ReaderToolOutputException error) {
        item.Status = "output-error";
        item.Message = error.Message;
    }

    private sealed record ReaderToolFolderWork(
        string SourcePath, string OutputPath, string? AssetsPath, ReaderToolFolderItem Item);
}

internal sealed class ReaderToolFolderReport {
    public string Schema => "officeimo.reader.folder-report.v1";
    public string SourceRoot { get; init; } = string.Empty;
    public bool IsComplete => Items.All(static item => item.Status == "exported" && item.Extraction?.Status == "read");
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
