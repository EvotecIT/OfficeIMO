using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using OfficeIMO.Access;

namespace OfficeIMO.Tool.Commands.Access;

internal static class AccessCommand {
    internal const string Usage = """
OfficeIMO.Tool - Access inspection, export and comparison

Usage:
  officeimo access inspect <input> [--max-input-bytes <bytes>]
  officeimo access export-table <input> --table <name> --output <path.csv|path.xlsx> [--max-rows <count>] [--max-input-bytes <bytes>]
  officeimo access export-attachments <input> --table <name> --column <name> --output <directory> [--max-rows <count>] [--max-attachment-bytes <bytes>] [--max-input-bytes <bytes>]
  officeimo access compare <baseline> <candidate> [--table <name>] [--max-rows <count>] [--max-input-bytes <bytes>]

  --table <name>                  Select one local table for export or a primary-key row comparison.
  --column <name>                 Select one attachment column for export.
  --output <path>                 Create a new CSV, XLSX or attachment directory.
  --max-rows <count>              Limit each selected table scan. The default is 1,000,000 rows.
  --max-attachment-bytes <bytes>  Limit total decoded attachment bytes. The default is 256 MiB.
  --max-input-bytes <bytes>       Limit bytes per input database. The default is 64 MiB.

All commands write versioned JSON to standard output. Comparison reports differences in JSON.
Table export supports scalar columns. Use export-attachments for attachment fields.
CSV escapes formula-like text. XLSX writes text as literal cells.
""";

    private const long DefaultMaxRows = 1_000_000;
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
            long maxRows = arguments.MaximumRows ?? DefaultMaxRows;
            using AccessDocument source = await LoadAsync(arguments.Input, arguments, token).ConfigureAwait(false);
            switch (arguments.Operation) {
                case AccessOperation.Inspect:
                    await WriteJsonAsync(output, AccessAudit.Inspect(source, token),
                        AccessCommandJsonContext.Default.AccessAuditSnapshot, token).ConfigureAwait(false);
                    break;
                case AccessOperation.ExportTable:
                    await WriteJsonAsync(output, AccessTableExport.Write(source, arguments.Table!, arguments.Destination!, maxRows, token),
                        AccessCommandJsonContext.Default.AccessTableExportReport, token).ConfigureAwait(false);
                    break;
                case AccessOperation.ExportAttachments:
                    await WriteJsonAsync(output, ExportAttachments(source, arguments, maxRows, token),
                        AccessCommandJsonContext.Default.AccessAttachmentExportReport, token).ConfigureAwait(false);
                    break;
                case AccessOperation.Compare:
                    using (AccessDocument candidate = await LoadAsync(arguments.ComparisonInput!, arguments, token).ConfigureAwait(false)) {
                        await WriteJsonAsync(output, AccessAudit.Compare(source, candidate, arguments.Table, maxRows, token),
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
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or KeyNotFoundException) {
            return await FailAsync(error, OfficeImoToolExitCode.UnsupportedInput, exception.Message).ConfigureAwait(false);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidOperationException or ArgumentException) {
            return await FailAsync(error, OfficeImoToolExitCode.OperationFailed, exception.Message).ConfigureAwait(false);
        }
    }

    private static Task<AccessDocument> LoadAsync(string path, AccessArguments arguments, CancellationToken token) =>
        AccessDocument.LoadAsync(path, CreateLoadOptions(arguments), token);

    internal static AccessLoadOptions CreateLoadOptions(AccessArguments arguments) {
        bool export = arguments.Operation is AccessOperation.ExportTable or AccessOperation.ExportAttachments;
        var options = new AccessLoadOptions {
            AccessMode = DocumentAccessMode.ReadOnly,
            DecodeApplicationObjects = !export,
            TableNames = export ? [arguments.Table!] : null
        };
        if (arguments.MaximumInputBytes is long bytes) {
            options.MaxInputBytes = bytes;
            options.MaxPages = Math.Max(1, (int)(bytes / MinimumAccessPageBytes));
        }
        if (arguments.MaximumRows is long rows) {
            // Attachment export enforces the parent limit separately from the native backing scan.
            options.MaxRows = arguments.Operation == AccessOperation.ExportAttachments ? Math.Max(options.MaxRows, rows) : rows;
        }
        return options;
    }

    private static AccessAttachmentExportReport ExportAttachments(AccessDocument document, AccessArguments arguments,
        long maxRows, CancellationToken token) {
        try {
            return AccessExtraction.ExportAttachments(document, arguments.Table!, arguments.Column!, arguments.Destination!,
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

internal sealed class AccessCliOutputException(string message, Exception innerException) : IOException(message, innerException);

[JsonSourceGenerationOptions(WriteIndented = true, PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase, UseStringEnumConverter = true)]
[JsonSerializable(typeof(AccessAuditSnapshot))]
[JsonSerializable(typeof(AccessAuditComparison))]
[JsonSerializable(typeof(AccessAttachmentExportReport))]
[JsonSerializable(typeof(AccessTableExportReport))]
internal sealed partial class AccessCommandJsonContext : JsonSerializerContext;
