using System.Text;

namespace OfficeIMO.Reader;

/// <summary>
/// Table export payload formats.
/// </summary>
public enum ReaderTableExportFormat {
    /// <summary>Comma-separated values.</summary>
    Csv,

    /// <summary>GitHub-style Markdown table.</summary>
    Markdown,

    /// <summary>JSON table sidecar.</summary>
    Json
}

/// <summary>
/// Options controlling how table export bundles are materialized.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderTableExportMaterializationOptions {
    /// <summary>
    /// Creates the destination directory when it does not exist. Defaults to true.
    /// </summary>
    public bool CreateDirectory { get; set; } = true;

    /// <summary>
    /// What happens when a file with the same deterministic filename exists. <see cref="OfficeFileConflictPolicy.Replace"/>,
    /// the default, replaces it; <see cref="OfficeFileConflictPolicy.Fail"/> leaves it and records the item as skipped.
    /// <see cref="OfficeFileConflictPolicy.Rename"/> is not supported, because the filenames are deterministic.
    /// </summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Replace;

    /// <summary>
    /// Writes CSV payloads. Defaults to true.
    /// </summary>
    public bool IncludeCsv { get; set; } = true;

    /// <summary>
    /// Writes Markdown payloads. Defaults to true.
    /// </summary>
    public bool IncludeMarkdown { get; set; } = true;

    /// <summary>
    /// Writes JSON payloads. Defaults to true.
    /// </summary>
    public bool IncludeJson { get; set; } = true;

    /// <summary>
    /// Optional export predicate used to materialize only selected table bundles.
    /// </summary>
    public Func<ReaderTableExportBundle, bool>? Predicate { get; set; }
}

/// <summary>
/// Result for a single table sidecar materialization attempt.
/// </summary>
public sealed class ReaderTableMaterializedExport {
    /// <summary>
    /// Export bundle that owns the payload.
    /// </summary>
    public ReaderTableExportBundle Export { get; set; } = new ReaderTableExportBundle();

    /// <summary>
    /// Payload format.
    /// </summary>
    public ReaderTableExportFormat Format { get; set; }

    /// <summary>
    /// Deterministic filename used for this materialization attempt.
    /// </summary>
    public string? FileName { get; set; }

    /// <summary>
    /// Full output path when payloads are written to a directory.
    /// </summary>
    public string? Path { get; set; }

    /// <summary>
    /// True when the payload was written or streamed.
    /// </summary>
    public bool Written { get; set; }

    /// <summary>
    /// Explanation when the payload was skipped.
    /// </summary>
    public string? SkippedReason { get; set; }
}

/// <summary>
/// Helpers for writing or streaming table export sidecars.
/// </summary>
public static class ReaderTableExportMaterializer {
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    /// <summary>
    /// Writes table export sidecars to <paramref name="directoryPath"/> using each bundle's deterministic filename stem.
    /// </summary>
    /// <param name="exports">Table export bundles.</param>
    /// <param name="directoryPath">Destination directory.</param>
    /// <param name="options">Materialization options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static IReadOnlyList<ReaderTableMaterializedExport> WriteTableExportsToDirectory(
        this IEnumerable<ReaderTableExportBundle> exports,
        string directoryPath,
        ReaderTableExportMaterializationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(exports);
        ArgumentException.ThrowIfNullOrWhiteSpace(directoryPath);

        ReaderTableExportMaterializationOptions effectiveOptions = options ?? new ReaderTableExportMaterializationOptions();

        RequireSupportedConflict(effectiveOptions.FileConflict);
        List<ReaderTableExportBundle> selectedExports = ReaderMaterializationPreflight.ToList(
            SelectExports(exports, effectiveOptions),
            cancellationToken);
        if (effectiveOptions.CreateDirectory) {
            Directory.CreateDirectory(directoryPath);
        } else if (!Directory.Exists(directoryPath)) {
            throw new DirectoryNotFoundException("Directory '" + directoryPath + "' does not exist.");
        }
        EnsureUniqueFileNames(
            selectedExports,
            effectiveOptions,
            ReaderFileSystemSemantics.GetFileNameComparer(directoryPath),
            cancellationToken);

        var results = new List<ReaderTableMaterializedExport>();
        foreach (ReaderTableExportBundle export in selectedExports) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (ReaderTableExportFormat format in SelectFormats(effectiveOptions)) {
                cancellationToken.ThrowIfCancellationRequested();
                string fileName = ResolveFileName(export, format);
                string outputPath = System.IO.Path.Combine(directoryPath, fileName);
                string payload = GetPayload(export, format);

                if (effectiveOptions.FileConflict != OfficeFileConflictPolicy.Replace && File.Exists(outputPath)) {
                    results.Add(Skipped(export, format, fileName, outputPath, "Destination file already exists."));
                    continue;
                }

                if (!ReaderFileCommit.WriteAllBytes(outputPath, Utf8NoBom.GetBytes(payload), effectiveOptions.FileConflict == OfficeFileConflictPolicy.Replace)) {
                    results.Add(Skipped(export, format, fileName, outputPath, "Destination file exists or is being committed."));
                    continue;
                }
                results.Add(new ReaderTableMaterializedExport {
                    Export = export,
                    Format = format,
                    FileName = fileName,
                    Path = outputPath,
                    Written = true
                });
            }
        }

        return results;
    }

    /// <summary>
    /// Streams table export sidecars to a caller-owned callback without writing files.
    /// </summary>
    /// <param name="exports">Table export bundles.</param>
    /// <param name="writeExport">Callback that receives each export, format, and readable payload stream.</param>
    /// <param name="options">Materialization options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static IReadOnlyList<ReaderTableMaterializedExport> StreamTableExports(
        this IEnumerable<ReaderTableExportBundle> exports,
        Action<ReaderTableExportBundle, ReaderTableExportFormat, Stream> writeExport,
        ReaderTableExportMaterializationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(exports);
        ArgumentNullException.ThrowIfNull(writeExport);

        ReaderTableExportMaterializationOptions effectiveOptions = options ?? new ReaderTableExportMaterializationOptions();

        RequireSupportedConflict(effectiveOptions.FileConflict);
        var results = new List<ReaderTableMaterializedExport>();
        foreach (ReaderTableExportBundle export in SelectExports(exports, effectiveOptions)) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (ReaderTableExportFormat format in SelectFormats(effectiveOptions)) {
                cancellationToken.ThrowIfCancellationRequested();
                string payload = GetPayload(export, format);
                byte[] bytes = Utf8NoBom.GetBytes(payload);
                using var stream = new MemoryStream(bytes, writable: false);
                writeExport(export, format, stream);
                results.Add(new ReaderTableMaterializedExport {
                    Export = export,
                    Format = format,
                    FileName = ResolveFileName(export, format),
                    Written = true
                });
            }
        }

        return results;
    }

    private static IEnumerable<ReaderTableExportBundle> SelectExports(IEnumerable<ReaderTableExportBundle> exports, ReaderTableExportMaterializationOptions options) {
        foreach (ReaderTableExportBundle? export in exports) {
            if (export == null) {
                continue;
            }

            if (options.Predicate == null || options.Predicate(export)) {
                yield return export;
            }
        }
    }

    private static IEnumerable<ReaderTableExportFormat> SelectFormats(ReaderTableExportMaterializationOptions options) {
        if (options.IncludeCsv) yield return ReaderTableExportFormat.Csv;
        if (options.IncludeMarkdown) yield return ReaderTableExportFormat.Markdown;
        if (options.IncludeJson) yield return ReaderTableExportFormat.Json;
    }

    private static string ResolveFileName(ReaderTableExportBundle export, ReaderTableExportFormat format) {
        string prefix = string.IsNullOrWhiteSpace(export.FileNamePrefix) ? export.Id : export.FileNamePrefix;
        if (string.IsNullOrWhiteSpace(prefix)) {
            prefix = "table-export";
        }

        string fileName = OfficeDocumentAssetNaming.BuildFileName(prefix, GetExtension(format));
        fileName = System.IO.Path.GetFileName(fileName);
        return string.IsNullOrWhiteSpace(fileName) ? OfficeDocumentAssetNaming.BuildFileName("table-export", GetExtension(format)) : fileName;
    }

    private static string GetPayload(ReaderTableExportBundle export, ReaderTableExportFormat format) {
        switch (format) {
            case ReaderTableExportFormat.Csv:
                return export.Csv ?? string.Empty;
            case ReaderTableExportFormat.Markdown:
                return export.Markdown ?? string.Empty;
            case ReaderTableExportFormat.Json:
                return export.Json ?? string.Empty;
            default:
                throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported table export format.");
        }
    }

    private static string GetExtension(ReaderTableExportFormat format) {
        switch (format) {
            case ReaderTableExportFormat.Csv:
                return ".csv";
            case ReaderTableExportFormat.Markdown:
                return ".md";
            case ReaderTableExportFormat.Json:
                return ".json";
            default:
                throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported table export format.");
        }
    }

    private static void EnsureUniqueFileNames(
        IEnumerable<ReaderTableExportBundle> exports,
        ReaderTableExportMaterializationOptions options,
        IEqualityComparer<string> fileNameComparer,
        CancellationToken cancellationToken) {
        var fileNames = new HashSet<string>(fileNameComparer);
        foreach (ReaderTableExportBundle export in exports) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (ReaderTableExportFormat format in SelectFormats(options)) {
                cancellationToken.ThrowIfCancellationRequested();
                string fileName = ResolveFileName(export, format);
                if (!fileNames.Add(fileName)) {
                    throw new InvalidOperationException(
                        "Multiple table exports target the same filename: " + fileName);
                }
            }
        }
    }

    private static ReaderTableMaterializedExport Skipped(ReaderTableExportBundle export, ReaderTableExportFormat format, string fileName, string? path, string reason) {
        return new ReaderTableMaterializedExport {
            Export = export,
            Format = format,
            FileName = fileName,
            Path = path,
            Written = false,
            SkippedReason = reason
        };
    }

    private static void RequireSupportedConflict(OfficeFileConflictPolicy conflict) {
        if (conflict != OfficeFileConflictPolicy.Replace && conflict != OfficeFileConflictPolicy.Fail)
            throw new ArgumentOutOfRangeException(nameof(conflict), conflict, "Materialized files have deterministic names, so FileConflict must be Replace or Fail.");
    }
}
