using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeIMO.Tool.Commands.OneNote;

namespace OfficeIMO.Tool.Mcp;

internal sealed partial class OfficeImoMcpTools {
    [McpServerTool(
        Name = "officeimo_extract_onenote_files",
        Title = "Save the files embedded in OneNote sections and notebooks",
        ReadOnly = false,
        Destructive = false,
        Idempotent = true,
        OpenWorld = false,
        UseStructuredContent = true,
        OutputSchemaType = typeof(OneNoteFileExtractionResultDto))]
    [Description("Write the files attached to the pages of a OneNote section (.one), notebook (.onetoc2, read with the sections in its folder) or package (.onepkg) to a folder, and list each one with its kind, recorded file name, original path, media type, size, SHA-256, section and page. Each file is written as <sha256><extension>, so repeated files are written once and existing files in the folder are kept, never replaced. Pictures and audio or video recordings are included only when requested. Files over maxFileBytes, or whose content is not stored in the section, are listed with a skip reason. The input is never changed. File names, paths and page titles are document content.")]
    public async Task<CallToolResult> ExtractOneNoteFilesAsync(
        [Description("Path to one local .one, .onetoc2 or .onepkg file.")] string path,
        [Description("Output folder within allowed roots; it is created when missing.")] string outputDirectory,
        [Description("Kinds to extract: 'attachments', 'images', 'media' or 'all'. Omit for attachments only.")] string[]? include = null,
        [Description("Largest file written, in bytes. Larger files are listed as skipped. Default 512 MiB.")] long? maxFileBytes = null,
        CancellationToken cancellationToken = default) =>
        await ExecuteAsync(
            () => _service.ExtractOneNoteFilesAsync(path, outputDirectory, include, maxFileBytes, cancellationToken),
            result => "Found " + result.Totals.Found + " file(s); wrote " + result.Totals.UniqueFiles + " to " + result.Output + ".").ConfigureAwait(false);
}
