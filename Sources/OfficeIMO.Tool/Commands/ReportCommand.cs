using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands;

internal static class ReportCommand {
    internal const string Usage = """
        Usage:
          officeimo report inspect <input.rpt|rdl|rdlc> [--format-key-file <file>]
          officeimo report inspect <directory> [--find <name>] [--recurse] [--format-key-file <file>]
          officeimo report inspect <input.rpt> --compare <other.rpt> [--format-key-file <file>]
          officeimo report export <input.rpt|rdl|rdlc> <output.pdf|xlsx|docx|html|rtf|csv|json|xml>
              [--data <file.json>] [--parameter <name>=<value>] [--saved-data] [--format-key-file <file>] [--dataset <name>]
              [--excel-layout <data|pages>] [--html-layout <pages|responsive>] [--require-no-loss] [--force]

        Options:
          --find <name>                     Match Crystal table aliases, fields, formulas and parameters by substring.
          --recurse                         Include nested folders in a Crystal report search.
          --compare <other.rpt>             List changes to the first definition in the second, omitting values.
          --data <file.json>                Rows by dataset name, and optionally parameter values.
          --parameter <name>=<value>        A report parameter. Repeat it for more parameters or more values.
          --saved-data                      Use the rows saved in a Crystal report.
          --format-key-file <file>          The 16-byte key for encrypted Crystal reports, as raw bytes or 32 hex digits.
          --dataset <name>                  The dataset written to a CSV file.
          --excel-layout <data|pages>       Rows as tables (default) or one worksheet per page.
          --html-layout <pages|responsive>  Report pages, or a layout that adapts to the window.
          --require-no-loss                 Fail instead of listing differences from the report.
          --force                           Replace an existing output.
        """;

    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error, CancellationToken token) {
        if (args is ["--help" or "-h" or "help"]) {
            await output.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        string? destination = null;
        try {
            token.ThrowIfCancellationRequested();
            if (args.Length < 2 || args[0] is not ("inspect" or "export")) return await UsageAsync().ConfigureAwait(false);
            string input = args[1];
            bool export = args[0] == "export";
            if (export && args.Length < 3) return await UsageAsync().ConfigureAwait(false);
            if (!TryReadOptions(args.AsSpan(export ? 3 : 2), export, out var conversion, out var inspection))
                return await UsageAsync().ConfigureAwait(false);
            var options = (OfficeReportExportOptions)conversion.RouteOptions!;
            bool directory = !export && Directory.Exists(input);
            if ((!directory && (inspection.Find != null || inspection.Recurse))
                || (inspection.Compare != null && (directory || !OfficeReportInspection.IsCrystal(input) || !OfficeReportInspection.IsCrystal(inspection.Compare))))
                return await UsageAsync().ConfigureAwait(false);
            if (!directory) {
                if (!OfficeReportInspection.Supports(input)) throw new NotSupportedException("Expected an RPT, RDL or RDLC file.");
                if (!File.Exists(input) || inspection.Compare != null && !File.Exists(inspection.Compare))
                    throw new FileNotFoundException("The report file was not found.");
            }
            if (options.DataPath != null && !File.Exists(options.DataPath)) throw new FileNotFoundException("The data file was not found.");
            if (inspection.KeyFile is { } keyFile) {
                if (!File.Exists(keyFile)) throw new FileNotFoundException("The format key file was not found.");
                options.Crystal.FormatKey = OfficeReportExportResult.ReadFormatKey(keyFile);
            }
            if (!export) {
                var settings = CrystalReportLoadOptions.UntrustedDefaults;
                settings.FormatKey = options.Crystal.FormatKey;
                if (directory) {
                    var found = CrystalReport.Search(input, inspection.Find, inspection.Recurse, settings, token);
                    await WriteItemsAsync(found).ConfigureAwait(false);
                } else if (inspection.Compare is { } other) {
                    var before = await CrystalReport.ReadDefinitionAsync(input, settings, token).ConfigureAwait(false);
                    var after = await CrystalReport.ReadDefinitionAsync(other, settings, token).ConfigureAwait(false);
                    await WriteItemsAsync(before.Compare(after, token)).ConfigureAwait(false);
                } else {
                    var summary = OfficeReportInspection.Inspect(input, settings.FormatKey, cancellationToken: token);
                    await output.WriteLineAsync(AgentJson.Serialize(summary)).ConfigureAwait(false);
                }
                return (int)OfficeImoToolExitCode.Success;
            }
            destination = args[2];
            var result = await OfficeReportExportResult.ExportAsync(input, destination, conversion, token).ConfigureAwait(false);
            await output.WriteLineAsync(AgentJson.Serialize(result)).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        } catch (OperationCanceledException) {
            await error.WriteLineAsync("Report command cancelled.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException
            or System.Text.Json.JsonException or System.Xml.XmlException or NotSupportedException or ArgumentException
            or FormatException or InvalidOperationException) {
            var code = ex switch {
                FileNotFoundException => OfficeImoToolExitCode.InputNotFound,
                _ when OfficeIMO.Core.Internal.OfficeInputFailure.Is(ex) => OfficeImoToolExitCode.UnsupportedInput,
                _ when OfficeIMO.Core.Internal.OfficeContentLimit.Is(ex) => OfficeImoToolExitCode.OperationFailed,
                IOException or UnauthorizedAccessException when destination != null => OfficeImoToolExitCode.OutputFailed,
                InvalidOperationException => OfficeImoToolExitCode.OperationFailed,
                _ => OfficeImoToolExitCode.UnsupportedInput
            };
            string message = OfficeReportExportResult.DescribeFailure(ex) ?? OfficeImoToolExitCodes.Describe(code);
            await error.WriteLineAsync(message).ConfigureAwait(false);
            return (int)code;
        }

        async Task WriteItemsAsync<T>(IReadOnlyList<T> items) {
            token.ThrowIfCancellationRequested();
            await output.WriteAsync('[').ConfigureAwait(false);
            for (int i = 0; i < items.Count; i++) {
                token.ThrowIfCancellationRequested();
                if (i != 0) await output.WriteAsync(',').ConfigureAwait(false);
                await output.WriteAsync(AgentJson.Serialize(items[i])).ConfigureAwait(false);
            }
            await output.WriteLineAsync("]").ConfigureAwait(false);
        }

        async Task<int> UsageAsync() {
            await error.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Usage;
        }
    }

    private sealed class InspectionOptions {
        internal string? KeyFile { get; set; }
        internal string? Compare { get; set; }
        internal string? Find { get; set; }
        internal bool Recurse { get; set; }
    }

    private static bool TryReadOptions(ReadOnlySpan<string> args, bool export, out OfficeConversionOptions conversion,
        out InspectionOptions inspection) {
        var options = new OfficeReportExportOptions();
        conversion = new OfficeConversionOptions { FileConflict = OfficeFileConflictPolicy.Fail, RouteOptions = options };
        inspection = new InspectionOptions();
        var parameters = new Dictionary<string, object?>(StringComparer.Ordinal);
        for (int index = 0; index < args.Length; index++) {
            string name = args[index];
            if (!export && name is not ("--format-key-file" or "--find" or "--compare" or "--recurse")) return false;
            if (!export && name == "--recurse") {
                if (inspection.Recurse) return false;
                inspection.Recurse = true;
                continue;
            }
            if (name == "--saved-data") { options.Crystal.UseSavedData = true; continue; }
            if (name == "--require-no-loss") { conversion.LossPolicy = OfficeLossPolicy.Fail; continue; }
            if (name == "--force") { conversion.FileConflict = OfficeFileConflictPolicy.Replace; continue; }
            if (++index >= args.Length) return false;
            string value = args[index];
            switch (name) {
                case "--data": options.DataPath = value; break;
                case "--format-key-file" when inspection.KeyFile == null: inspection.KeyFile = value; break;
                case "--find" when !export && inspection.Find == null && ValidValue(value): inspection.Find = value; break;
                case "--compare" when !export && inspection.Compare == null && ValidValue(value): inspection.Compare = value; break;
                case "--dataset": options.DatasetName = value; break;
                case "--excel-layout" when value is "data" or "pages":
                    options.ExcelLayout = value == "pages" ? ReportExcelLayout.Pages : ReportExcelLayout.Data;
                    break;
                case "--html-layout" when value is "pages" or "responsive":
                    options.HtmlLayout = value == "pages" ? ReportHtmlLayout.Pages : ReportHtmlLayout.Responsive;
                    break;
                case "--parameter":
                    int separator = value.IndexOf('=');
                    if (separator < 1) return false;
                    string key = value[..separator], text = value[(separator + 1)..];
                    parameters[key] = parameters.TryGetValue(key, out object? earlier)
                        ? earlier is string[] several ? [.. several, text] : new[] { (string)earlier!, text } : text;
                    break;
                default: return false;
            }
        }
        if (parameters.Count > 0) options.Parameters = parameters;
        return true;

        static bool ValidValue(string value) => !string.IsNullOrWhiteSpace(value) && !value.StartsWith("--", StringComparison.Ordinal);
    }
}
