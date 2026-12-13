using OfficeIMO.Tool.Agent;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands;

internal static class ReportCommand {
    internal const string Usage = "officeimo report inspect <input.rpt|input.rdl|input.rdlc>\nofficeimo report export <input.rdl|input.rdlc> <data.json> <output.pdf|output.xlsx>";

    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error, CancellationToken token) {
        if (args is ["--help" or "-h" or "help"]) {
            await output.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        bool writing = false;
        try {
            token.ThrowIfCancellationRequested();
            return await ExecuteAsync().ConfigureAwait(false);
        } catch (OperationCanceledException) {
            await error.WriteLineAsync("Report command cancelled.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Cancelled;
        } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException
            or System.Text.Json.JsonException or System.Xml.XmlException or NotSupportedException or ArgumentException
            or OfficeIMO.Reporting.ReportException or FormatException or InvalidOperationException) {
            var code = ex switch {
                IOException or UnauthorizedAccessException when writing => OfficeImoToolExitCode.OutputFailed,
                FileNotFoundException or DirectoryNotFoundException => OfficeImoToolExitCode.InputNotFound,
                OfficeIMO.Reporting.ReportException or InvalidOperationException => OfficeImoToolExitCode.OperationFailed,
                _ => OfficeImoToolExitCode.UnsupportedInput
            };
            await error.WriteLineAsync(OfficeImoToolExitCodes.Describe(code)).ConfigureAwait(false);
            return (int)code;
        }

        async Task<int> ExecuteAsync() {
            if (args is ["export", var definition, var data, var destination]) {
                if (!File.Exists(definition) || !File.Exists(data)) {
                    await error.WriteLineAsync("Report definition or bindings were not found.").ConfigureAwait(false);
                    return (int)OfficeImoToolExitCode.InputNotFound;
                }
                var format = Path.GetExtension(destination).ToLowerInvariant() switch {
                    ".pdf" => OfficeIMO.Reporting.ReportOutputs.Pdf,
                    ".xlsx" => OfficeIMO.Reporting.ReportOutputs.LayoutXlsx,
                    _ => throw new NotSupportedException()
                };
                var snapshot = OfficeReportExport.Prepare(definition, data, format, token);
                writing = true;
                var export = await OfficeReportExport.SaveAsync(snapshot, destination, cancellationToken: token).ConfigureAwait(false);
                await output.WriteLineAsync(AgentJson.Serialize(export)).ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.Success;
            }
            if (args is not ["inspect", var input]) {
                await error.WriteLineAsync(Usage).ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.Usage;
            }
            if (!OfficeReportInspection.Supports(input)) {
                await error.WriteLineAsync(Usage).ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.UnsupportedInput;
            }
            if (!File.Exists(input)) {
                await error.WriteLineAsync("Report file was not found.").ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.InputNotFound;
            }
            var result = OfficeReportInspection.Inspect(input, token);
            await output.WriteLineAsync(AgentJson.Serialize(result)).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
    }
}
