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
        if (args is ["export", var definition, var data, var destination]) {
            if (!File.Exists(definition) || !File.Exists(data)) {
                await error.WriteLineAsync("Report definition or bindings were not found.").ConfigureAwait(false);
                return (int)OfficeImoToolExitCode.InputNotFound;
            }
            var export = OfficeReportExport.Export(definition, data, destination, token);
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
