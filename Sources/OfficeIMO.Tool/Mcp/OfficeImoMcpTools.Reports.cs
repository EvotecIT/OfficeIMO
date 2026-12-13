using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Mcp;

internal sealed partial class OfficeImoMcpTools {
    [McpServerTool(Name = "officeimo_inspect_report", Title = "Inspect a report file",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false,
        UseStructuredContent = true, OutputSchemaType = typeof(OfficeReportInspection))]
    [Description("Show what a Crystal Reports (RPT), RDL or RDLC file contains and which outputs it supports, without running it. Encrypted Crystal reports stay blocked unless the server was started with a format key.")]
    public async Task<CallToolResult> InspectReportAsync(
        [Description("Local RPT, RDL or RDLC file.")] string path,
        CancellationToken cancellationToken = default) =>
        await ExecuteAsync(() => _service.InspectReportAsync(path, cancellationToken),
            result => result.Format + " / " + (result.Finding ?? result.Profile)).ConfigureAwait(false);

    [McpServerTool(Name = "officeimo_export_report", Title = "Export a report file",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false,
        UseStructuredContent = true, OutputSchemaType = typeof(OfficeReportExportResult))]
    [Description("Export a Crystal Reports (RPT), RDL or RDLC file to PDF, Excel, Word, HTML, RTF, CSV, JSON or XML with local JSON rows or the rows saved in a Crystal report. Never runs queries. The result lists differences from the report.")]
    public async Task<CallToolResult> ExportReportAsync(
        [Description("Local RPT, RDL or RDLC file.")] string path,
        [Description("Output file. The extension selects the format: .pdf, .xlsx, .docx, .html, .rtf, .csv, .json or .xml.")] string outputPath,
        [Description("JSON file: {\"datasets\":{\"name\":[{\"field\":value}]}}, or an array of rows for a report with one dataset.")] string? dataPath = null,
        [Description("Report parameter values by name.")] Dictionary<string, string>? parameters = null,
        [Description("Dataset written to a .csv file. Needed when the report has several.")] string? datasetName = null,
        [Description("Use the rows saved in a Crystal report instead of dataPath. Works only when the server was started with a format key.")] bool useSavedData = false,
        [Description("Replace an existing output file.")] bool overwrite = false, CancellationToken cancellationToken = default) =>
        await ExecuteAsync(() => _service.ExportReportAsync(path, outputPath, dataPath, parameters, datasetName, useSavedData, overwrite, cancellationToken),
            result => result.Format + (result.PageCount is { } pages ? " / " + pages + " pages" : null)).ConfigureAwait(false);
}
