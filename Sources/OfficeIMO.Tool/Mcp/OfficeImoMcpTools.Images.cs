using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeIMO.Tool.Agent;

namespace OfficeIMO.Tool.Mcp;

internal sealed partial class OfficeImoMcpTools {
    [McpServerTool(Name = "officeimo_export_images", Title = "Render pages, slides or worksheets as images", ReadOnly = false,
        Destructive = false, Idempotent = false, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Render the pages of a Word, PDF, RTF, ODT, EPUB or email document, the slides of a PowerPoint or ODP presentation, the worksheets of an Excel or ODS workbook, or a Visio drawing into a new folder through the owning engine's image export. Formats: png, jpeg, webp, tiff, svg. The source is never changed. Returns image paths, sizes and diagnostic codes.")]
    public Task<CallToolResult> ExportImagesAsync(
        [Description("Local source document within allowed roots: .docx, .xlsx, .pptx, .pdf, .vsdx, .odt, .ods, .odp, .rtf, .eml or .epub (macro-enabled and template variants included).")] string path,
        [Description("New output folder within allowed roots.")] string outputDirectory,
        [Description("png, jpeg, webp, tiff, or svg.")] string format = "png",
        [Description("Optional one-based selection of pages, slides or worksheets in caller order, for example 1-3,last. Worksheets also accept names.")] string? pages = null,
        [Description("Output density, where 1 is 96 pixels per inch; greater than 0 and at most 8.")] double scale = 1,
        [Description("Maximum input bytes, 1-268435456.")] long maxInputBytes = 268435456,
        [Description("Maximum aggregate output bytes, 1-536870912.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecuteSafePdfAsync(() => _service.ExportImagesAsync(path, outputDirectory, format,
            pages, scale, maxInputBytes, maxOutputBytes, maxOutputCharacters, cancellationToken),
            result => "Exported " + result.ArtifactCount + " image(s) to " + result.OutputPath + ".", result => result.Succeeded);
}
