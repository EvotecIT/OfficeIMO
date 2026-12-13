using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal Task<OfficeReportInspection> InspectReportAsync(string path, CancellationToken cancellationToken) {
        string input = _pathPolicy.ResolveInput(path);
        if (!OfficeReportInspection.Supports(input)) throw new AgentUsageException("Expected an RPT, RDL or RDLC file.");
        if (!File.Exists(input)) throw new FileNotFoundException("Report file was not found.", input);
        return Task.FromResult(OfficeReportInspection.Inspect(input, cancellationToken));
    }
    internal Task<OfficeReportExportResult> ExportReportAsync(string path, string dataPath, string outputPath,
        CancellationToken token) {
        string input = _pathPolicy.ResolveInput(path);
        string data = _pathPolicy.ResolveInput(dataPath);
        string destination = _pathPolicy.ResolveOutput(outputPath);
        return OfficeReportExport.ExportAsync(input, data, destination,
            new ReportPublicationGuard(new(_pathPolicy, input), new(_pathPolicy, data)), token);
    }

    private sealed class ReportPublicationGuard(AgentConversionPublicationGuard definition,
        AgentConversionPublicationGuard bindings) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) =>
            await definition.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false) &&
            await bindings.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false);
    }
}
