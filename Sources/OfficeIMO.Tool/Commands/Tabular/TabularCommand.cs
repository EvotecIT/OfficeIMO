using System.Data.Common;
using OfficeIMO.Csv;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;

namespace OfficeIMO.Tool.Commands.Tabular;

internal static class TabularCommand {
    // Every workbook provider the tool ships. The formats the command accepts are the ones these providers and
    // DataConversion support, so a new provider adds its formats here without another list to update.
    private static readonly DataConversionOptions Providers = CreateProviders();

    private static DataConversionOptions CreateProviders() {
        var options = new DataConversionOptions();
        options.Formats.Add(ExcelDataFormats.Provider);
        options.Formats.Add(OdsDataFormats.Provider);
        return options;
    }

    /// <summary>Extensions, without the dot, of the formats the command reads.</summary>
    internal static IEnumerable<string> InputExtensions() => DataConversion.SupportedExtensions(Providers).Select(static extension => extension.TrimStart('.'));

    /// <summary>Extensions, without the dot, of the formats the command writes.</summary>
    internal static IEnumerable<string> OutputExtensions() =>
        DataConversion.SupportedExtensions(Providers, output: true).Select(static extension => extension.TrimStart('.'));

    internal const string Usage = """
OfficeIMO.Tool - tabular data

Usage:
  officeimo tabular sheets <workbook>
  officeimo tabular schema <workbook|csv|data> [--sheet <name>|--sheet-index <index>]
                           [--delimiter <character|\t>] [--no-header]
  officeimo tabular convert <input> <output> [--sheet <name>|--sheet-index <index>]
                            [--delimiter <character|\t>] [--output-delimiter <character|\t>]
                            [--no-header] [--force]

Workbooks: XLSX, XLSB, XLS and ODS; XLSM, XLTX, XLTM and XLAM are read but not written.
Data: CSV, TSV, JSON, JSON Lines, YAML, TOML and XML. The extension picks the format.
Conversion runs through OfficeIMO.Data.Conversions; CSV and TSV stream through OfficeIMO.Csv.
A workbook converted to CSV or TSV gives one sheet; to JSON, YAML, TOML or XML, every sheet unless one is chosen.
--delimiter controls delimited input; --output-delimiter controls delimited output.
Sheet and schema names escape backslashes and controls as \\, \t, \r, \n, or \uXXXX.
""";

    internal static async Task<int> RunAsync(
        string[] args,
        TextWriter standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken = default) {
        TabularArguments parsed;
        try {
            parsed = TabularArguments.Parse(args);
        } catch (TabularUsageException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            await standardError.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }

        if (parsed.Command == TabularCommandKind.Help) {
            await standardOutput.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        if (!File.Exists(parsed.InputPath)) {
            await standardError.WriteLineAsync("Input was not found: " + parsed.InputPath).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        }

        try {
            cancellationToken.ThrowIfCancellationRequested();
            ValidatePathOptions(parsed);
            return parsed.Command switch {
                TabularCommandKind.Sheets => await ListSheetsAsync(parsed, standardOutput, cancellationToken).ConfigureAwait(false),
                TabularCommandKind.Schema => await WriteSchemaAsync(parsed, standardOutput, cancellationToken).ConfigureAwait(false),
                TabularCommandKind.Convert => await ConvertAsync(parsed, standardOutput, standardError, cancellationToken).ConfigureAwait(false),
                _ => (int)OfficeImoToolExitCode.Usage
            };
        } catch (TabularUsageException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        } catch (OperationCanceledException) {
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (NotSupportedException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (TabularOutputException exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (Exception exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        } catch (Exception exception) when (OfficeIMO.Core.Internal.OfficeInputFailure.Is(exception)) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (IOException exception) when (!OfficeIMO.Core.Internal.OfficeContentLimit.Is(exception)) {
            await standardError.WriteLineAsync("I/O failed: " + exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (UnauthorizedAccessException exception) {
            await standardError.WriteLineAsync("Access failed: " + exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.UnsupportedInput;
        } catch (Exception exception) {
            await standardError.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static async Task<int> ListSheetsAsync(
        TabularArguments options,
        TextWriter output,
        CancellationToken cancellationToken) {
        EnsureWorkbookPath(options.InputPath, "sheets");
        IReadOnlyList<string> sheetNames = await Task.Run(() => SheetNames(options.InputPath, cancellationToken), cancellationToken).ConfigureAwait(false);
        foreach (string sheetName in sheetNames) {
            cancellationToken.ThrowIfCancellationRequested();
            await output.WriteLineAsync(EscapeOutputField(sheetName)).ConfigureAwait(false);
        }
        return (int)OfficeImoToolExitCode.Success;
    }

    private static async Task<int> WriteSchemaAsync(
        TabularArguments options,
        TextWriter output,
        CancellationToken cancellationToken) {
        using Stream input = OpenInput(options.InputPath);
        using DbDataReader reader = OpenReader(options, input, cancellationToken);
        await output.WriteLineAsync("ordinal\tname\ttype").ConfigureAwait(false);
        for (int ordinal = 0; ordinal < reader.FieldCount; ordinal++) {
            cancellationToken.ThrowIfCancellationRequested();
            await output.WriteLineAsync(
                ordinal + "\t" + EscapeOutputField(reader.GetName(ordinal)) + "\t" + FriendlyTypeName(reader.GetFieldType(ordinal)))
                .ConfigureAwait(false);
        }
        return (int)OfficeImoToolExitCode.Success;
    }

    // Script-friendly names in the JSON Schema vocabulary where one exists, rather than .NET type names.
    private static string FriendlyTypeName(Type type) {
        Type actual = Nullable.GetUnderlyingType(type) ?? type;
        return Type.GetTypeCode(actual) switch {
            TypeCode.String or TypeCode.Char => "string",
            TypeCode.Boolean => "boolean",
            TypeCode.SByte or TypeCode.Byte or TypeCode.Int16 or TypeCode.UInt16 or TypeCode.Int32 or TypeCode.UInt32
                or TypeCode.Int64 or TypeCode.UInt64 => "integer",
            TypeCode.Single or TypeCode.Double or TypeCode.Decimal => "number",
            TypeCode.DateTime => "datetime",
            _ when actual == typeof(DateTimeOffset) => "datetime",
            _ when actual == typeof(TimeSpan) => "duration",
            _ when actual == typeof(Guid) => "guid",
            _ when actual == typeof(byte[]) => "binary",
            _ => actual == typeof(object) ? "any" : actual.Name.ToLowerInvariant()
        };
    }

    private static async Task<int> ConvertAsync(
        TabularArguments options,
        TextWriter output,
        TextWriter error,
        CancellationToken cancellationToken) {
        string outputPath = options.OutputPath!;
        string outputDirectory = Path.GetDirectoryName(outputPath) ?? string.Empty;
        if (outputDirectory.Length != 0 && !Directory.Exists(outputDirectory)) {
            throw new TabularOutputException("Output directory does not exist: " + outputDirectory);
        }
        if (File.Exists(outputPath) && !options.Force) {
            throw new TabularOutputException("Output already exists. Use --force to replace it: " + outputPath);
        }

        string outputExtension = Path.GetExtension(outputPath);
        if (!DataConversion.SupportedExtensions(Providers, output: true).Contains(outputExtension, StringComparer.OrdinalIgnoreCase)) {
            throw new NotSupportedException("Output must use one of: "
                + string.Join(", ", OutputExtensions().Select(static extension => extension.ToUpperInvariant())) + ".");
        }
        string temporaryPath = Path.Combine(
            outputDirectory,
            Path.GetFileNameWithoutExtension(outputPath) + "." + Guid.NewGuid().ToString("N") + outputExtension);
        OfficeConversionReport? report;
        try {
            report = await WriteConversionAsync(options, temporaryPath, cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            File.Move(temporaryPath, outputPath, overwrite: options.Force);
        } catch {
            if (File.Exists(temporaryPath)) File.Delete(temporaryPath);
            throw;
        }

        // What the target format could not hold, such as a dropped null or formatting between workbook formats.
        if (report != null) {
            foreach (OfficeDiagnostic diagnostic in report.Diagnostics.Where(static d => d.LossKind != OfficeConversionLossKind.None)) {
                await error.WriteLineAsync(diagnostic.Severity + " " + diagnostic.Code + ": " + diagnostic.Message).ConfigureAwait(false);
            }
        }
        await output.WriteLineAsync("Converted to " + outputPath).ConfigureAwait(false);
        return (int)OfficeImoToolExitCode.Success;
    }

    // Conversion runs through OfficeIMO.Data.Conversions; the command maps its switches onto the conversion options.
    private static async Task<OfficeConversionReport?> WriteConversionAsync(
        TabularArguments options,
        string temporaryPath,
        CancellationToken cancellationToken) {
        bool inputIsCsv = IsCsvPath(options.InputPath);
        bool outputIsCsv = IsCsvPath(temporaryPath);
        bool inputIsWorkbook = IsWorkbookPath(options.InputPath), outputIsWorkbook = IsWorkbookPath(temporaryPath);
        if (inputIsWorkbook && outputIsWorkbook && string.Equals(
                Path.GetExtension(options.InputPath),
                Path.GetExtension(temporaryPath),
                StringComparison.OrdinalIgnoreCase)) {
            await CopyFileAsync(options.InputPath, temporaryPath, cancellationToken).ConfigureAwait(false);
            return null;
        }

        var conversion = new DataConversionOptions {
            Sheet = inputIsWorkbook ? SheetName(options, cancellationToken) : null
        };
        if (inputIsCsv) conversion.CsvReader = CsvReaderOptions(options, inferSchema: true);
        if (outputIsCsv) {
            CsvSaveOptions save = IsTsvPath(temporaryPath, options.OutputDelimiter)
                ? CsvProfiles.CreateSaveOptions(CsvProfile.Tsv)
                : new CsvSaveOptions { Delimiter = ResolveDelimiter(temporaryPath, options.OutputDelimiter) };
            save.IncludeHeader = options.HasHeaderRow;
            conversion.CsvSave = save;
        }

        foreach (OfficeIMO.Data.OfficeTableFormat provider in Providers.Formats) conversion.Formats.Add(provider);
        return await DataConversion.ConvertAsync(options.InputPath, temporaryPath, conversion, cancellationToken).ConfigureAwait(false);
    }

    internal static async Task CopyFileAsync(
        string inputPath,
        string outputPath,
        CancellationToken cancellationToken) {
        await using var input = new FileStream(
            inputPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.Read,
            128 * 1024,
            FileOptions.Asynchronous | FileOptions.SequentialScan);
        await using var output = new FileStream(
            outputPath,
            FileMode.CreateNew,
            FileAccess.Write,
            FileShare.None,
            128 * 1024,
            FileOptions.Asynchronous | FileOptions.SequentialScan);
        await input.CopyToAsync(output, 128 * 1024, cancellationToken).ConfigureAwait(false);
        await output.FlushAsync(cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static Stream OpenInput(string path) =>
        new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, FileOptions.SequentialScan);

    // The reader reads from input, which the caller keeps open until the reader is done.
    private static DbDataReader OpenReader(TabularArguments options, Stream input, CancellationToken cancellationToken) {
        if (IsCsvPath(options.InputPath)) {
            return CsvDocument.OpenReader(input, CsvReaderOptions(options, inferSchema: true), cancellationToken: cancellationToken);
        }

        if (IsWorkbookPath(options.InputPath)) {
            var read = new DataConversionOptions { Sheet = SheetName(options, cancellationToken), InferTypes = true };
            foreach (OfficeIMO.Data.OfficeTableFormat provider in Providers.Formats) read.Formats.Add(provider);
            return DataConversion.OpenSheet(input, Format(options.InputPath), read, options.HasHeaderRow, cancellationToken);
        }

        return StructuredDataReader.Open(input, Format(options.InputPath) switch {
            DataFormat.Json or DataFormat.JsonLines => OfficeIMO.OfficeDocumentFormat.Json,
            DataFormat.Yaml => OfficeIMO.OfficeDocumentFormat.Yaml,
            DataFormat.Toml => OfficeIMO.OfficeDocumentFormat.Toml,
            _ => OfficeIMO.OfficeDocumentFormat.Xml
        }, new DataConversionOptions { InferTypes = true, JsonLines = Format(options.InputPath) == DataFormat.JsonLines });
    }

    private static CsvReaderOptions CsvReaderOptions(TabularArguments options, bool inferSchema) {
        CsvReaderOptions read = IsTsvPath(options.InputPath, options.InputDelimiter)
            ? CsvProfiles.CreateReaderOptions(CsvProfile.Tsv)
            : new CsvReaderOptions {
                DetectDelimiter = ShouldDetectDelimiter(options),
                Delimiter = ResolveDelimiter(options.InputPath, options.InputDelimiter)
            };
        read.InferSchema = inferSchema;
        read.HasHeaderRow = options.HasHeaderRow;
        return read;
    }

    // The conversion selects sheets by name; an index is resolved against the workbook's sheet names.
    private static string? SheetName(TabularArguments options, CancellationToken cancellationToken) {
        if (options.SheetName is null && !options.SheetIndex.HasValue) return null;
        IReadOnlyList<string> names = SheetNames(options.InputPath, cancellationToken);
        EnsureSheetExists(options, names);
        return options.SheetName ?? names[options.SheetIndex!.Value];
    }

    // A missing sheet is a usage error that names the sheets, as in officeimo convert.
    private static void EnsureSheetExists(TabularArguments options, IReadOnlyList<string> names) {
        string? problem = options.SheetName is { } name
            ? names.Contains(name, StringComparer.OrdinalIgnoreCase) ? null : "Sheet '" + name + "' was not found."
            : options.SheetIndex!.Value < names.Count ? null : "Sheet index " + options.SheetIndex.Value + " is out of range.";
        if (problem != null)
            throw new TabularUsageException(problem + " The workbook has: " + string.Join(", ", names.Select(EscapeOutputField)) + ".");
    }

    private static IReadOnlyList<string> SheetNames(string path, CancellationToken cancellationToken) {
        using Stream input = OpenInput(path);
        return DataConversion.ReadSheetNames(input, Format(path), Providers, cancellationToken);
    }

    // .tsv without an explicit delimiter is IANA TSV: no quoting, quotes are data.
    private static bool IsTsvPath(string path, char? delimiter) => delimiter is null && IsTsv(path);

    private static bool IsTsv(string path) => DataConversion.FormatFromPath(path) == DataFormat.Tsv;

    private static char ResolveDelimiter(string path, char? delimiter) => delimiter ?? (IsTsv(path) ? '\t' : ',');

    private static bool ShouldDetectDelimiter(TabularArguments options) => !options.InputDelimiter.HasValue && !IsTsv(options.InputPath);

    private static string EscapeOutputField(string value) {
        if (string.IsNullOrEmpty(value)) return value;

        System.Text.StringBuilder? escaped = null;
        for (int index = 0; index < value.Length; index++) {
            char current = value[index];
            string? replacement = current switch {
                '\\' => "\\\\",
                '\t' => "\\t",
                '\r' => "\\r",
                '\n' => "\\n",
                _ when char.IsControl(current) =>
                    "\\u" + ((int)current).ToString("X4", System.Globalization.CultureInfo.InvariantCulture),
                _ => null
            };
            if (replacement == null) {
                escaped?.Append(current);
                continue;
            }

            escaped ??= new System.Text.StringBuilder(value.Length + 8).Append(value, 0, index);
            escaped.Append(replacement);
        }

        return escaped?.ToString() ?? value;
    }

    // The format an extension names, when DataConversion and the registered providers support it.
    private static DataFormat Format(string path) =>
        DataConversion.FormatFromPath(path) is { } format && DataConversion.IsSupported(format, Providers) ? format
            : throw new NotSupportedException("'" + Path.GetExtension(path) + "' is not a supported tabular format. Use one of: "
                + string.Join(", ", InputExtensions().Select(static extension => extension.ToUpperInvariant())) + ".");

    private static bool IsCsvPath(string path) => Format(path) is DataFormat.Csv or DataFormat.Tsv;

    private static bool IsWorkbookPath(string path) => Format(path) is DataFormat.Xlsx or DataFormat.Xlsb or DataFormat.Xls or DataFormat.Ods;

    private static void ValidatePathOptions(TabularArguments options) {
        bool inputIsCsv = IsCsvPath(options.InputPath);
        bool inputIsWorkbook = IsWorkbookPath(options.InputPath);
        bool outputIsCsv = options.OutputPath is not null && IsCsvPath(options.OutputPath);
        if (!inputIsWorkbook && (options.SheetName is not null || options.SheetIndex.HasValue)) {
            throw new NotSupportedException("--sheet and --sheet-index apply only to workbook input.");
        }
        if (!inputIsCsv && options.InputDelimiter.HasValue) {
            throw new NotSupportedException("--delimiter applies only to CSV or TSV input.");
        }
        if (options.Command != TabularCommandKind.Convert && options.OutputDelimiter.HasValue) {
            throw new NotSupportedException("--output-delimiter applies only to delimited conversion output.");
        }
        if (options.Command == TabularCommandKind.Convert && !outputIsCsv && options.OutputDelimiter.HasValue) {
            throw new NotSupportedException("--output-delimiter applies only to CSV or TSV output.");
        }

        bool outputIsWorkbook = options.OutputPath is not null && IsWorkbookPath(options.OutputPath);
        if (options.Command == TabularCommandKind.Convert &&
            inputIsWorkbook &&
            outputIsWorkbook &&
            (options.SheetName is not null || options.SheetIndex.HasValue)) {
            throw new NotSupportedException("Sheet selection is available when converting a workbook to CSV, TSV or data, not workbook-to-workbook conversion.");
        }
        if (!options.HasHeaderRow && !inputIsCsv && !(options.Command == TabularCommandKind.Convert ? outputIsCsv : inputIsWorkbook)) {
            throw new NotSupportedException(options.Command == TabularCommandKind.Convert && inputIsWorkbook && outputIsWorkbook
                ? "--no-header does not apply to workbook-to-workbook conversion."
                : "--no-header applies only to CSV or TSV on either side of a conversion, or to a workbook schema.");
        }
    }

    private static void EnsureWorkbookPath(string path, string operation) {
        if (!IsWorkbookPath(path)) {
            throw new NotSupportedException(operation + " requires a workbook: XLSX, XLSB, XLS or ODS.");
        }
    }
}

internal sealed class TabularOutputException : Exception {
    internal TabularOutputException(string message) : base(message) { }
}
