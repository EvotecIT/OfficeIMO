using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Mcp;

internal sealed partial class OfficeImoMcpTools {
    [McpServerTool(Name = "officeimo_inspect_report", Title = "Inspect report definition readiness",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false,
        UseStructuredContent = true, OutputSchemaType = typeof(OfficeReportInspection))]
    [Description("Inspect an RPT, RDL or RDLC definition without running it. Returns per-output compilation codes. Protected Crystal content stays blocked. No credentials, saved rows or data sources are used.")]
    public async Task<CallToolResult> InspectReportAsync(
        [Description("Path to one local report.")] string path, CancellationToken cancellationToken = default) =>
        await ExecuteAsync(() => _service.InspectReportAsync(path, cancellationToken),
            result => result.Format + " / " + (result.Finding ?? result.Profile)).ConfigureAwait(false);
}
