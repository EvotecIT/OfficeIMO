using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeIMO.Pdf;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Mcp;

internal sealed partial class OfficeImoMcpTools {
    [McpServerTool(Name = "officeimo_plan_pdf_print", Title = "Plan PDF sheets without printing", ReadOnly = true,
        Destructive = false, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfPrintPlanResult))]
    [Description("Return a bounded sheet-plan summary through the reusable print planner. Enforces PDF printing permissions. No printer queue or device is contacted.")]
    public Task<CallToolResult> PdfPrintPlanAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Optional document-relative page selection, at most 100000 pages including repeats.")] string? pages = null,
        [Description("A4, Letter, Legal, or A3.")] string paper = "A4",
        [Description("auto, portrait, or landscape.")] string orientation = "auto",
        [Description("Source pages per sheet, 1, 2, 4, 6, or 9.")] int pagesPerSheet = 1,
        [Description("fit, actual, fill, or custom.")] string scale = "fit",
        [Description("Uniform paper margin in points.")] double margin = 18,
        [Description("Host-admitted environment-variable name containing a source password.")] string? passwordEnvironmentVariable = null,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 2000,
        [Description("Percentage of source physical size, 1-1000; used with custom scale. Overflow is clipped.")] double customScalePercent = 100,
        [Description("top-left, top, top-right, left, center, right, bottom-left, bottom, or bottom-right.")] string alignment = "center",
        [Description("all, odd, or even; filters original source page numbers after resolving pages, retaining their order.")] string pageSubset = "all",
        [Description("color or grayscale; treatment requested for prepared sheet pixels.")] string colorMode = "color",
        [Description("Left paper margin in points; null uses margin.")] double? marginLeft = null,
        [Description("Top paper margin in points; null uses margin.")] double? marginTop = null,
        [Description("Right paper margin in points; null uses margin.")] double? marginRight = null,
        [Description("Bottom paper margin in points; null uses margin.")] double? marginBottom = null,
        CancellationToken cancellationToken = default) => ExecuteSafePdfAsync(() => _service.PdfPrintPlanAsync(path, pages, paper,
            orientation, pagesPerSheet, scale, margin, passwordEnvironmentVariable, maxOutputCharacters, cancellationToken,
            customScalePercent, alignment, pageSubset, colorMode, marginLeft, marginTop, marginRight, marginBottom),
            result => "Planned " + result.SheetCount + " sheet(s); no printing was requested.");

    [McpServerTool(Name = "officeimo_list_pdf_ocr_providers", Title = "List configured PDF OCR providers", ReadOnly = true,
        Destructive = false, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfOcrProvidersResult))]
    [Description("List the OCR provider ids explicitly registered by the trusted server host. No ambient plugin scanning or installation occurs.")]
    public CallToolResult PdfOcrProviders([Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 2000) =>
        Execute(() => _service.PdfOcrProviders(maxOutputCharacters), result => "Configured " + result.ProviderCount + " OCR provider(s).");

    [McpServerTool(Name = "officeimo_extract_pdf_pages", Title = "Copy selected PDF pages", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Copy an ordered page selection into a separate PDF. The source is never changed. Returns artifact metadata and diagnostic codes, never text.")]
    public Task<CallToolResult> ExtractPdfPagesAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Ordered document-relative selection, for example last,1-3 or odd.")] string pages,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum selected pages, 1-100000.")] int maxPages = 100,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.PdfAsync(path, outputPath, "extract",
            Settings(pages, passwordEnvironmentVariable, overwrite, maxPages, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_decrypt_pdf", Title = "Create an unencrypted PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write an unencrypted copy of a PDF opened with its owner password. Signatures and permissions follow the engine's policy; the source is never changed. Passwords never enter tool arguments or results.")]
    public Task<CallToolResult> DecryptPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Host-admitted environment-variable name containing the owner password.")] string passwordEnvironmentVariable,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.PdfAsync(path, outputPath, "decrypt",
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_flatten_pdf", Title = "Create a raster PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Replace each page with its rendered appearance in a separate PDF. Text, forms, links, signatures and attachments are not copied, so the call requires acknowledgeRasterOutput.")]
    public Task<CallToolResult> FlattenPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Required: rendered appearances only; text, forms, links, signatures and attachments are omitted.")] bool acknowledgeRasterOutput = false,
        [Description("Optional document-relative page selection.")] string? pages = null,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum selected pages, 1-100000.")] int maxPages = 100,
        [Description("Sampling DPI, 36-600.")] double dpi = 150,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.PdfAsync(path, outputPath, "flatten",
            Settings(pages, passwordEnvironmentVariable, overwrite, maxPages, dpi, maxInputBytes, maxOutputBytes, acknowledgeRasterOutput),
            maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_optimize_pdf", Title = "Create a smaller PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write a smaller copy of a PDF to a separate destination, without loss by default. An image quality or a target size also compresses photos and scans, which loses detail. The source is never changed.")]
    public Task<CallToolResult> OptimizePdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots. Required unless estimateOnly is true.")] string? outputPath = null,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        [Description("Best image quality kept: original (lossless), high, medium or low.")] string imageQuality = "original",
        [Description("Largest acceptable copy in bytes. Images lose only as much quality as needed; optimization.targetSizeReached tells whether it fits.")] long? targetSizeBytes = null,
        [Description("Report the expected size without writing a copy.")] bool estimateOnly = false,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => {
            PdfOptimizationOptions optimization = PdfOptimizationSettings.Create(imageQuality, targetSizeBytes);
            PdfWorkflowSettings settings = Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes);
            if (estimateOnly) return Task.FromResult(_service.EstimatePdfOptimization(path, optimization, settings, maxOutputCharacters, cancellationToken: cancellationToken));
            if (string.IsNullOrWhiteSpace(outputPath)) throw new AgentUsageException("outputPath is required unless estimateOnly is true.");
            return _service.PdfAsync(path, outputPath, "optimize", settings, maxOutputCharacters, optimization, cancellationToken);
        });

    [McpServerTool(Name = "officeimo_sanitize_pdf", Title = "Create a PDF copy without active content", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write a copy of a PDF without scripts, actions and other active content to a separate destination. The source is never changed.")]
    public Task<CallToolResult> SanitizePdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.PdfAsync(path, outputPath, "sanitize",
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_add_pdf_page_numbers", Title = "Add page numbers to a PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write page numbers on a copy of a PDF. Signed PDFs are refused, because the change would break the signature. The source is never changed.")]
    public Task<CallToolResult> AddPdfPageNumbersAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Wording of each number: {n} is the page's number and {total} the last one, for example 'Page {n} of {total}'.")] string text = "{n}",
        [Description("Number of the first page in the document.")] int start = 1,
        [Description("top-left, top-center, top-right, bottom-left, bottom-center, or bottom-right.")] string position = "bottom-center",
        [Description("Text size in points, 6-36. Long wording gets smaller to stay on one line.")] double fontSize = 10,
        [Description("Optional document-relative page selection, such as 1-3,last or odd.")] string? pages = null,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.AddPdfPageNumbersAsync(path, outputPath,
            new PdfPageNumberSettings { Text = text, Start = start, Position = position, FontSize = fontSize },
            Settings(pages, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken));

    [McpServerTool(Name = "officeimo_add_pdf_watermark", Title = "Add a watermark to a PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write words across the pages of a copy of a PDF. Signed PDFs are refused, because the change would break the signature. The source is never changed.")]
    public Task<CallToolResult> AddPdfWatermarkAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Words to write on one line, at most 200 characters.")] string text,
        [Description("Largest share of the page the words take up, 10-100 percent.")] double size = 65,
        [Description("Opacity, 1-100 percent.")] double opacity = 25,
        [Description("diagonal or level.")] string direction = "diagonal",
        [Description("gray, red, or blue.")] string color = "gray",
        [Description("Draw the words beneath the page content.")] bool behindContent = false,
        [Description("Optional document-relative page selection, such as 1-3,last or odd.")] string? pages = null,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.AddPdfWatermarkAsync(path, outputPath,
            new PdfWatermarkSettings { Text = text, Size = size, Opacity = opacity, Direction = direction, Color = color, BehindContent = behindContent },
            Settings(pages, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken));

    [McpServerTool(Name = "officeimo_crop_pdf", Title = "Crop the pages of a PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Crop the pages of a copy of a PDF by distances from the page edges as displayed. Cropped content is hidden, not removed from the file. Signed PDFs are refused. The source is never changed.")]
    public Task<CallToolResult> CropPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Points to crop from every edge.")] double margin = 0,
        [Description("Points to crop from the left edge; null uses margin.")] double? marginLeft = null,
        [Description("Points to crop from the top edge; null uses margin.")] double? marginTop = null,
        [Description("Points to crop from the right edge; null uses margin.")] double? marginRight = null,
        [Description("Points to crop from the bottom edge; null uses margin.")] double? marginBottom = null,
        [Description("Optional document-relative page selection, such as 1-3,last or odd.")] string? pages = null,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.CropPdfAsync(path, outputPath,
            new PdfCropSettings { Margin = margin, Left = marginLeft, Top = marginTop, Right = marginRight, Bottom = marginBottom },
            Settings(pages, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken));

    [McpServerTool(Name = "officeimo_protect_pdf", Title = "Create a password-protected PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write an AES-256 encrypted copy of a PDF. Passwords come only from environment variables that the host admitted. Signed PDFs are refused. The source is never changed.")]
    public Task<CallToolResult> ProtectPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Host-admitted environment-variable name containing the password to open the copy; null lets anybody open it.")] string? openPasswordEnvironmentVariable = null,
        [Description("Host-admitted environment-variable name containing the password that guards the restrictions; required with deny.")] string? permissionsPasswordEnvironmentVariable = null,
        [Description("What the copy doesn't allow: printing, copying, changes. Screen readers keep access.")] string[]? deny = null,
        [Description("Host-admitted environment-variable name containing the owner password of a source that is already protected.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.ProtectPdfAsync(path, outputPath,
            new PdfProtectionSettings {
                OpenPasswordEnvironmentVariable = openPasswordEnvironmentVariable,
                PermissionsPasswordEnvironmentVariable = permissionsPasswordEnvironmentVariable, Deny = deny ?? []
            },
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken));

    [McpServerTool(Name = "officeimo_sign_pdf", Title = "Create a signed PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = false, OpenWorld = true, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write a copy of a PDF signed with a certificate file, with an invisible signature or one shown on a page, and optionally a trusted timestamp. Earlier signatures stay valid. Only a timestamp server that the host admitted is contacted; it receives a hash, not the PDF. The certificate password comes only from an environment variable that the host admitted. The source is never changed.")]
    public Task<CallToolResult> SignPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Local .pfx or .p12 certificate file with a private key, within allowed roots.")] string certificatePath,
        [Description("Host-admitted environment-variable name containing the certificate password.")] string? certificatePasswordEnvironmentVariable = null,
        [Description("Optional reason recorded in the signature.")] string? reason = null,
        [Description("Optional place recorded in the signature.")] string? location = null,
        [Description("Page that shows the signature: a number or last. Giving page, position or imagePath makes the signature visible; the default page is 1.")] string? page = null,
        [Description("Place of a visible signature: top-left, top-center, top-right, bottom-left, bottom-center, bottom-right (default), or its distance from the left and top page edges in points, such as 72,600. It is 200 by 64 points and shows signer, reason, location and date.")] string? position = null,
        [Description("Optional local picture within allowed roots, shown beside the text of a visible signature.")] string? imagePath = null,
        [Description("Host-admitted RFC 3161 timestamp server address. Without it nothing is contacted. If no trusted timestamp is obtained, nothing is written.")] string? timestampServer = null,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.SignPdfAsync(path, outputPath,
            new PdfSigningSettings {
                Certificate = certificatePath, CertificatePasswordEnvironmentVariable = certificatePasswordEnvironmentVariable, Reason = reason, Location = location,
                Page = page, Position = position, Image = imagePath, TimestampServer = timestampServer
            },
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_repair_pdf", Title = "Create a repaired PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Write a repaired copy of a PDF with a damaged structure, after checking that it reads cleanly. Signed, encrypted and undamaged PDFs are refused. The source is never changed.")]
    public Task<CallToolResult> RepairPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.RepairPdfAsync(path, outputPath,
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken));

    [McpServerTool(Name = "officeimo_plan_pdf_repair", Title = "Check whether a PDF needs a repair", ReadOnly = true,
        Destructive = false, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Report whether a PDF has a damaged structure and whether officeimo_repair_pdf can write a repaired copy. Nothing is written.")]
    public Task<CallToolResult> PlanPdfRepairAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Host-admitted environment-variable name containing the source password.")] string? passwordEnvironmentVariable = null,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.PlanPdfRepairAsync(path,
            Settings(null, passwordEnvironmentVariable, false, 100, 150, maxInputBytes, 536870912), maxOutputCharacters, cancellationToken));

    [McpServerTool(Name = "officeimo_convert_pdf_to_pdfa", Title = "Create a PDF/A copy", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Convert a PDF to PDF/A in a separate explicit destination. Conversion fixes what it can without moving page content and reports its changes; when the source cannot be made compliant it writes nothing and reports the violations by location and object number. Counts are exact; entries are trimmed to maxOutputCharacters and truncated is true when any are left out. Fonts and ICC profiles must be files within allowed roots.")]
    public Task<CallToolResult> ConvertToPdfAAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("1b, 2b, 2u, 3b, 3u, 4, or 4f.")] string profile = "2b",
        [Description("remove or refuse: what happens to embedded files that PDF/A-1, PDF/A-2 and PDF/A-4 cannot carry.")] string attachments = "remove",
        [Description("Font faces for fonts the source does not embed, as family=path or family:bold|italic|bold-italic=path. Each family needs a regular face.")] string[]? fonts = null,
        [Description("installed-fonts or none: whether fonts installed on the server may also be embedded.")] string fontSubstitution = "installed-fonts",
        [Description("Optional ICC profile file for the output intent, for example a CMYK profile for device CMYK content.")] string? outputIntent = null,
        [Description("Output condition identifier for outputIntent, for example FOGRA39.")] string? outputConditionIdentifier = null,
        [Description("Host-admitted environment-variable name containing the owner password of an encrypted source.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.ConvertToPdfAAsync(path, outputPath,
            new PdfAWorkflowSettings {
                Profile = profile, Attachments = attachments, Fonts = fonts ?? [], FontSubstitution = fontSubstitution,
                OutputIntent = outputIntent, OutputConditionIdentifier = outputConditionIdentifier
            },
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_split_pdf", Title = "Split a PDF into separate parts", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Split consecutive pages into a separate explicit output folder, reopen every part, and publish the folder as a unit. A destination containing the source is rejected. A bounded artifact sample may omit files; artifactCount describes the complete output.")]
    public Task<CallToolResult> SplitPdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate output folder within allowed roots.")] string outputDirectory,
        [Description("Consecutive pages per part, 1-100000.")] int pagesPerDocument = 1,
        [Description("Maximum parts, 1-100000.")] int maxParts = 100,
        [Description("Host-admitted environment-variable name containing a source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing destination folder and its files.")] bool overwrite = false,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum aggregate output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.SplitPdfAsync(path, outputDirectory, pagesPerDocument,
            Settings(null, passwordEnvironmentVariable, overwrite, maxParts, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_ocr_pdf", Title = "Create a searchable PDF copy", ReadOnly = false,
        Destructive = true, Idempotent = false, OpenWorld = true, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Add searchable text through a provider explicitly registered by the server host. Provider assemblies, executables, model paths and options are trusted startup configuration and cannot be supplied through this tool. Preserves page count and returns bounded metadata; confidence is recognition evidence, not accuracy proof.")]
    public Task<CallToolResult> SearchablePdfAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Registered provider id, for example tesseract-cli.")] string providerId,
        [Description("Optional document-relative recognition page selection.")] string? pages = null,
        [Description("Provider language expression, for example eng or eng+pol.")] string? language = null,
        [Description("Minimum accepted provider confidence, 0-1.")] double minimumConfidence = 0.5,
        [Description("Host-admitted environment-variable name containing a source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum recognized pages, 1-100000.")] int maxPages = 100,
        [Description("Recognition raster DPI, 36-600.")] double dpi = 150,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.SearchablePdfAsync(path, outputPath, providerId,
            Settings(pages, passwordEnvironmentVariable, overwrite, maxPages, dpi, maxInputBytes, maxOutputBytes),
            language, minimumConfidence, maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_extract_pdf_assets", Title = "Extract PDF assets", ReadOnly = false,
        Destructive = false, Idempotent = false, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Save images, embedded font programs, ICC profiles, page SVGs, and JSON and HTML reports locally. The destination must be a new folder.")]
    public Task<CallToolResult> ExtractPdfAssetsAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("New output folder within allowed roots.")] string outputDirectory,
        [Description("Write supported image soft masks as 32-bit RGBA PNGs.")] bool compositeSoftMasks = true,
        [Description("Host-admitted environment-variable name containing a source password.")] string? passwordEnvironmentVariable = null,
        [Description("Maximum source pages, 1-100000.")] int maxPages = 500,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum aggregate output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => Task.FromResult(_service.ExtractPdfAssets([path], outputDirectory,
            compositeSoftMasks, Settings(null, passwordEnvironmentVariable, false, maxPages, 150, maxInputBytes, maxOutputBytes),
            maxOutputCharacters, cancellationToken)));

    [McpServerTool(Name = "officeimo_export_pdf_pages", Title = "Render selected PDF pages", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Render selected pages into a separate explicit folder through the reusable image-export workflow. Outputs are decoded and validated before publication. Formats: png, jpeg, webp, tiff, svg.")]
    public Task<CallToolResult> ExportPdfPagesAsync(
        [Description("Local source PDF within allowed roots.")] string path,
        [Description("Separate output folder within allowed roots.")] string outputDirectory,
        [Description("png, jpeg, webp, tiff, or svg.")] string format = "png",
        [Description("Optional document-relative page selection.")] string? pages = null,
        [Description("Host-admitted environment-variable name containing a source password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output folder and its files.")] bool overwrite = false,
        [Description("Maximum exported pages, 1-100000.")] int maxPages = 100,
        [Description("Sampling DPI, 36-600.")] double dpi = 150,
        [Description("Maximum input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum aggregate output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.ExportPdfPagesAsync(path, outputDirectory, format,
            Settings(pages, passwordEnvironmentVariable, overwrite, maxPages, dpi, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    [McpServerTool(Name = "officeimo_assemble_pdf", Title = "Assemble PDF and image files", ReadOnly = false,
        Destructive = true, Idempotent = true, OpenWorld = false, UseStructuredContent = true, OutputSchemaType = typeof(AgentPdfWorkflowResult))]
    [Description("Assemble ordered explicit local PDF/raster-image files into one separate PDF. All source paths and the destination must be within allowed roots. Folder, archive and heterogeneous Office intake remain available through workflow assemble in the CLI.")]
    public Task<CallToolResult> AssemblePdfAsync(
        [Description("From 1 through 100 ordered local PDF/raster-image paths.")] string[] paths,
        [Description("Separate destination .pdf within allowed roots.")] string outputPath,
        [Description("Host-admitted environment-variable name containing a source-PDF password.")] string? passwordEnvironmentVariable = null,
        [Description("Explicit permission to replace an existing output copy.")] bool overwrite = false,
        [Description("Maximum aggregate input bytes, 1-2147483591.")] long maxInputBytes = 268435456,
        [Description("Maximum output bytes, 1-2147483591.")] long maxOutputBytes = 536870912,
        [Description("Maximum serialized result characters, 512-64000.")] int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) => ExecutePdfAsync(() => _service.AssemblePdfAsync(paths, outputPath,
            Settings(null, passwordEnvironmentVariable, overwrite, 100, 150, maxInputBytes, maxOutputBytes), maxOutputCharacters, cancellationToken: cancellationToken));

    private static PdfWorkflowSettings Settings(string? pages, string? password, bool overwrite, int maxPages, double dpi,
        long inputBytes, long outputBytes, bool acknowledge = false) => new() {
        Pages = pages, PasswordEnvironmentVariable = password, Overwrite = overwrite, MaxPages = maxPages,
        Dpi = dpi, MaxInputBytes = inputBytes, MaxOutputBytes = outputBytes, AcknowledgeRasterOutput = acknowledge
    };

    private static Task<CallToolResult> ExecutePdfAsync(Func<Task<AgentPdfWorkflowResult>> action) =>
        ExecuteSafePdfAsync(action, result => "PDF " + result.Operation + ": " + result.Status + "; " + result.ArtifactCount + " artifact(s)." +
            (result.Succeeded || result.Summary is null ? "" : " " + result.Summary), result => result.Succeeded);

    private static Task<CallToolResult> ExecuteSafePdfAsync<T>(Func<Task<T>> action, Func<T, string> summary,
        Func<T, bool>? succeeded = null) where T : class => ExecuteSafeAsync(async () => {
            T result = await action().ConfigureAwait(false);
            CallToolResult response = Success(result, summary(result));
            response.IsError = succeeded is not null && !succeeded(result);
            return response;
        });

    private static async Task<CallToolResult> ExecuteSafeAsync(Func<Task<CallToolResult>> action) {
        try {
            return await action().ConfigureAwait(false);
        } catch (AgentUsageException exception) { return Error(exception.Message); }
        catch (UnauthorizedAccessException) { return Error("Access to the file was refused. Check allowed roots, file permissions, and trusted provider configuration."); }
        catch (FileNotFoundException) { return Error("The selected local input or configured OCR provider assembly was not found."); }
        catch (OperationCanceledException) { throw; }
        catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            return Error(WorkflowFailureText.Describe(exception) ?? "The operation failed (" + exception.GetType().Name + "). Check host configuration and diagnostic codes; no provider message or document text is returned.");
        }
    }
}
