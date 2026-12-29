using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using OfficeIMO.Access;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands.Access;

internal static class AccessCommand {
    internal const string Usage = """
OfficeIMO.Tool - Access inspection, conversion, export and comparison

Usage:
  officeimo access edit <input> --changes <edits.json> --output <copy> [--dry-run] [--max-rows <count>] [--max-input-bytes <bytes>]
  officeimo access convert <input> --output <path.mdb|path.accdb> [--dry-run] [--allow-loss] [--max-rows <count>] [--max-input-bytes <bytes>]
  officeimo access inspect <input> [--max-input-bytes <bytes>]
  officeimo access export-table <input> --table <name> --output <path.csv|path.xlsx> [--max-rows <count>] [--max-input-bytes <bytes>]
  officeimo access export-attachments <input> --table <name> --column <name> --output-directory <directory> [--max-rows <count>] [--max-attachment-bytes <bytes>] [--max-input-bytes <bytes>]
  officeimo access compare <baseline> <candidate> [--table <name>] [--max-rows <count>] [--max-input-bytes <bytes>]

  --table <name>                  Select one local table for export or a primary-key row comparison.
  --column <name>                 Select one attachment column for export.
  --output <path>                 Create a new database, CSV or XLSX file.
  --output-directory <directory>  Create the attachment directory.
  --dry-run                       Validate edits or conversion without creating output.
  --allow-loss                    Accept reported caption and description omissions.
  --max-rows <count>              Limit each selected table scan. The default is 100,000,000 rows.
  --max-attachment-bytes <bytes>  Limit total decoded attachment bytes. The default is 256 MiB.
  --max-input-bytes <bytes>       Limit bytes per input database. The default is 512 MiB.

All commands write versioned JSON to standard output. Comparison reports differences in JSON.
Table export supports scalar columns. Use export-attachments for attachment fields.
CSV escapes formula-like text. XLSX writes text as literal cells.
""";

    private const long DefaultMaxRows = 100_000_000;
    private const long DefaultMaxAttachmentBytes = 256L * 1024 * 1024;
    private const int MinimumAccessPageBytes = 2048;

    internal static async Task<int> RunAsync(string[] args, Stream output, TextWriter error, CancellationToken token) {
        if (args.Length == 0 || args[0] == "help" || args.Any(argument => argument is "--help" or "-h")) {
            await output.WriteAsync(Encoding.UTF8.GetBytes(Usage + "\n").AsMemory(), token).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        AccessArguments arguments;
        try {
            arguments = AccessArguments.Parse(args);
        } catch (ArgumentException exception) {
            return await FailAsync(error, OfficeImoToolExitCode.Usage, exception.Message).ConfigureAwait(false);
        }

        try {
            long maxRows = arguments.MaxRows ?? DefaultMaxRows;
            using AccessDocument source = await LoadAsync(arguments.Input, arguments, token).ConfigureAwait(false);
            switch (arguments.Operation) {
                case AccessOperation.Edit:
                    var edits = AccessRowBatch.ReadFile(arguments.Changes!, token);
                    AccessEditResult preview;
                    try {
                        preview = AccessRowBatch.Apply(source, edits, arguments.Destination!, token);
                    } catch (AccessDestinationExistsException exception) {
                        throw new AccessCliOutputException(exception.Message, exception);
                    }
                    if (!arguments.DryRun) {
                        try {
                            source.Save(arguments.Destination!, new AccessSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }, token);
                        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                            throw new AccessCliOutputException("Unable to publish the edited database. Choose a new writable destination.", exception);
                        }
                        preview = preview with { Written = true };
                    }
                    await WriteJsonAsync(output, preview, AccessCommandJsonContext.Default.AccessEditResult, token).ConfigureAwait(false);
                    break;
                case AccessOperation.Convert:
                    return await ConvertAsync(source, arguments, output, error, token).ConfigureAwait(false);
                case AccessOperation.Inspect:
                    await WriteJsonAsync(output, source.Audit(token),
                        AccessCommandJsonContext.Default.AccessAuditSnapshot, token).ConfigureAwait(false);
                    break;
                case AccessOperation.ExportTable:
                    await WriteJsonAsync(output, ExportTable(source, arguments, maxRows, token),
                        AccessCommandJsonContext.Default.AccessTableExportReport, token).ConfigureAwait(false);
                    break;
                case AccessOperation.ExportAttachments:
                    await WriteJsonAsync(output, ExportAttachments(source, arguments, maxRows, token),
                        AccessCommandJsonContext.Default.AccessAttachmentExportReport, token).ConfigureAwait(false);
                    break;
                case AccessOperation.Compare:
                    using (AccessDocument candidate = await LoadAsync(arguments.ComparisonInput!, arguments, token).ConfigureAwait(false)) {
                        await WriteJsonAsync(output, source.CompareTo(candidate,
                            new AccessCompareOptions { TableName = arguments.Table, MaxRows = maxRows }, token),
                            AccessCommandJsonContext.Default.AccessAuditComparison, token).ConfigureAwait(false);
                    }
                    break;
            }
            return (int)OfficeImoToolExitCode.Success;
        } catch (OperationCanceledException) {
            return await FailAsync(error, OfficeImoToolExitCode.Cancelled, "Access operation cancelled.").ConfigureAwait(false);
        } catch (AccessCliOutputException exception) {
            return await FailAsync(error, OfficeImoToolExitCode.OutputFailed, exception.Message).ConfigureAwait(false);
        } catch (Exception exception) when (exception is FileNotFoundException or DirectoryNotFoundException) {
            return await FailAsync(error, OfficeImoToolExitCode.InputNotFound, "An Access input file was not found.").ConfigureAwait(false);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or KeyNotFoundException
            or OfficeLimitExceededException || OfficeIMO.Core.Internal.OfficeInputFailure.Is(exception)) {
            return await FailAsync(error, OfficeImoToolExitCode.UnsupportedInput, exception.Message).ConfigureAwait(false);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidOperationException or ArgumentException) {
            return await FailAsync(error, OfficeImoToolExitCode.OperationFailed, exception.Message).ConfigureAwait(false);
        }
    }

    private static async Task<int> ConvertAsync(AccessDocument document, AccessArguments arguments, Stream output,
        TextWriter error, CancellationToken token) {
        string path = arguments.Destination!;
        bool toMdb = Path.GetExtension(path).Equals(".mdb", StringComparison.OrdinalIgnoreCase);
        if (toMdb == (document.Format == AccessFileFormat.Mdb))
            return await FailAsync(error, OfficeImoToolExitCode.Usage, "Choose the other Access file format for conversion.").ConfigureAwait(false);

        var options = new AccessSaveOptions { LossPolicy = arguments.AllowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail, FileConflict = OfficeFileConflictPolicy.Fail };
        AccessConversionResult result;
        try {
            if (arguments.DryRun) {
                result = Assessment(document.AssessSave(path, options, token));
            } else {
                var report = document.Save(path, options, token);
                result = new(1, report.Source, report.Target, true, true, report.HasLoss,
                    report.Diagnostics.Select(d => new AccessConversionFinding(d.Code, d.Message, d.Location, d.LossKind)).ToArray());
            }
        } catch (AccessOperationNotSupportedException exception) {
            result = Assessment(exception.Report);
        } catch (OfficeLimitExceededException exception) {
            throw new AccessCliOutputException(exception.Message, exception);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new AccessCliOutputException("Unable to save the Access conversion. Close the source and choose a new writable destination.", exception);
        }
        await WriteJsonAsync(output, result, AccessCommandJsonContext.Default.AccessConversionResult, token).ConfigureAwait(false);
        return (int)(result.Supported ? OfficeImoToolExitCode.Success : OfficeImoToolExitCode.UnsupportedInput);

        AccessConversionResult Assessment(AccessOperationReport report) =>
            new(1, document.Profile.ToString(), report.TargetProfile.ToString(), report.Status == AccessOperationStatus.Supported,
                false, report.HasLoss, report.Diagnostics.Select(d =>
                    new AccessConversionFinding(d.Code, d.Message, d.Location, d.LossKind)).ToArray());
    }

    private static Task<AccessDocument> LoadAsync(string path, AccessArguments arguments, CancellationToken token) =>
        AccessDocument.LoadAsync(path, CreateLoadOptions(arguments), token);

    internal static AccessLoadOptions CreateLoadOptions(AccessArguments arguments) {
        bool export = arguments.Operation is AccessOperation.ExportTable or AccessOperation.ExportAttachments;
        var options = new AccessLoadOptions {
            AccessMode = arguments.Operation is AccessOperation.Convert or AccessOperation.Edit ? OfficeDocumentAccessMode.ReadWrite : OfficeDocumentAccessMode.ReadOnly,
            DecodeApplicationObjects = !export,
            TableNames = export ? [arguments.Table!] : null
        };
        if (arguments.MaxInputBytes is long bytes) {
            options.MaxInputBytes = bytes;
            options.MaxPages = Math.Max(1, (int)(bytes / MinimumAccessPageBytes));
        }
        if (arguments.MaxRows is long rows) {
            // Attachment export enforces the parent limit separately from the native backing scan.
            options.MaxRows = arguments.Operation == AccessOperation.ExportAttachments ? Math.Max(options.MaxRows, rows) : rows;
        }
        return options;
    }

    private static AccessTableExportReport ExportTable(AccessDocument document, AccessArguments arguments,
        long maxRows, CancellationToken token) {
        try {
            AccessTable table = document.Tables[arguments.Table!];
            var report = AccessTableExport.Save(table, arguments.Destination!, maxRows, token);
            return new AccessTableExportReport(1, document.Inspection?.Sha256, table.Name,
                Path.GetExtension(arguments.Destination!).TrimStart('.').ToLowerInvariant(), Path.GetFileName(arguments.Destination!),
                report.ItemsWritten, report.Diagnostics.Select(note => note.Message).ToArray());
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new AccessCliOutputException("Unable to publish the Access table export. Choose a new writable destination.", exception);
        }
    }

    private static AccessAttachmentExportReport ExportAttachments(AccessDocument document, AccessArguments arguments,
        long maxRows, CancellationToken token) {
        try {
            return document.Tables[arguments.Table!].ExportAttachments(arguments.Column!, arguments.Destination!,
                maxRows, arguments.MaximumAttachmentBytes ?? DefaultMaxAttachmentBytes, token);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new AccessCliOutputException("Unable to publish the Access attachment directory. Choose a new writable destination.", exception);
        }
    }

    private static async Task WriteJsonAsync<T>(Stream output, T result, JsonTypeInfo<T> typeInfo, CancellationToken token) {
        await JsonSerializer.SerializeAsync(output, result, typeInfo, token).ConfigureAwait(false);
        await output.WriteAsync("\n"u8.ToArray().AsMemory(), token).ConfigureAwait(false);
    }

    private static async Task<int> FailAsync(TextWriter error, OfficeImoToolExitCode code, string message) {
        await error.WriteLineAsync(message).ConfigureAwait(false);
        return (int)code;
    }
}

internal sealed record AccessConversionFinding(string Code, string Message, string? ObjectId, OfficeConversionLossKind LossKind);
internal sealed record AccessConversionResult(int SchemaVersion, string Source, string Target, bool Supported, bool Written,
    bool HasLoss, AccessConversionFinding[] Diagnostics);

internal sealed record AccessTableExportReport(int SchemaVersion, string? SourceSha256, string Table, string Format,
    string OutputFile, long RowsWritten, IReadOnlyList<string> Notes);

internal static class AccessTableExport {
    /// <summary>Writes a new CSV or XLSX file, chosen by the destination extension.</summary>
    internal static OfficeConversionReport Save(AccessTable table, string destination, long maxRows, CancellationToken token) {
        var options = new AccessTableExportOptions { MaxRows = maxRows, FileConflict = OfficeFileConflictPolicy.Fail };
        return Path.GetExtension(destination).ToLowerInvariant() switch {
            ".csv" => table.SaveAsCsv(destination, options, token),
            ".xlsx" => table.SaveAsExcel(destination, options, token),
            _ => throw new ArgumentException("Choose a CSV or XLSX output path.", nameof(destination))
        };
    }
}

/// <summary>Keeps the lower-case change names of the command output.</summary>
internal sealed class AccessChangeKindConverter() : JsonStringEnumConverter<AccessAuditChangeKind>(JsonNamingPolicy.CamelCase);

internal sealed class AccessCliOutputException(string message, Exception innerException) : IOException(message, innerException);

[JsonSourceGenerationOptions(WriteIndented = true, PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase, UseStringEnumConverter = true,
    Converters = [typeof(AccessChangeKindConverter)])]
[JsonSerializable(typeof(AccessEditResult))]
[JsonSerializable(typeof(AccessConversionResult))]
[JsonSerializable(typeof(AccessAuditSnapshot))]
[JsonSerializable(typeof(AccessAuditComparison))]
[JsonSerializable(typeof(AccessAttachmentExportReport))]
[JsonSerializable(typeof(AccessTableExportReport))]
internal sealed partial class AccessCommandJsonContext : JsonSerializerContext;
