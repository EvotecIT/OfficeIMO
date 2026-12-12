using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeIMO.Tool.Agent;

namespace OfficeIMO.Tool.Mcp;

internal sealed partial class OfficeImoMcpTools {
    [McpServerTool(Name = "officeimo_edit_access", Title = "Preview or save Access row edits in a new database",
        ReadOnly = false, Destructive = false, Idempotent = false, OpenWorld = false,
        UseStructuredContent = true, OutputSchemaType = typeof(AgentAccessEdit))]
    [Description("Validate an atomic batch of local Access row edits. Omit previewToken to preview without writing. Review the counts and requested changes with the user before repeating the same request with the returned token to write a new file. No queries or macros run.")]
    public Task<CallToolResult> EditAccessAsync(
        [Description("Authorized source MDB or ACCDB path.")] string path,
        [Description("New output path of the original format.")] string outputPath,
        [Description("JSON array of up to 10000 edits, 1 MiB total. Each has table, operation (insert, update or delete), Int32 key, and scalar values for insert or update. Omit values for delete.")] string editsJson,
        [Description("Token from a reviewed preview of the same source, destination and edits.")] string? previewToken = null,
        CancellationToken cancellationToken = default) =>
        ExecuteAsync(() => _service.EditAccessAsync(path, outputPath, editsJson, previewToken, cancellationToken),
            result => result.Result.Written ? "Saved an edited Access copy." : "Validated Access edits. Review the changes before saving.");

    [McpServerTool(Name = "officeimo_export_access", Title = "Export an Access table or attachment column",
        ReadOnly = false, Destructive = false, Idempotent = false, OpenWorld = false,
        UseStructuredContent = true, OutputSchemaType = typeof(AgentAccessExport))]
    [Description("Export a local scalar Access table to a new CSV or XLSX file. Choose an attachment column to write its files to a new directory instead. Stored names are untrusted metadata. Never open or execute extracted attachments automatically.")]
    public Task<CallToolResult> ExportAccessAsync(
        [Description("Authorized source MDB or ACCDB path.")] string path,
        [Description("New file path or a new directory for attachments.")] string outputPath,
        [Description("One local user table.")] string table,
        [Description("Optional attachment field. Total decoded size is limited to 64 MiB.")] string? attachmentColumn = null,
        [Description("Maximum rows, 1 through 100000.")] int maxRows = 10000,
        CancellationToken cancellationToken = default) =>
        ExecuteAsync(() => _service.ExportAccessAsync(path, outputPath, table, attachmentColumn, maxRows, cancellationToken),
            result => $"Exported {result.RowsWritten} rows and {result.AttachmentsWritten} attachments.");
}
