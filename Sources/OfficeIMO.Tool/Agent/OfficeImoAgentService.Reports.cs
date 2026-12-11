using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal Task<OfficeReportInspection> InspectReportAsync(string path, CancellationToken cancellationToken) {
        string input = _pathPolicy.ResolveInput(path);
        if (!OfficeReportInspection.Supports(input)) throw new AgentUsageException("Expected an RPT, RDL or RDLC file.");
        if (!File.Exists(input)) throw new FileNotFoundException("Report file was not found.", input);
        return Task.FromResult(OfficeReportInspection.Inspect(input, cancellationToken));
    }
}
