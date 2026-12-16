using System.Collections.ObjectModel;
using System.Text;
using OfficeIMO.Legacy;

namespace OfficeIMO;

/// <summary>Describes how a conversion route accepts its source content.</summary>
public enum OfficeConversionInputKind {
    /// <summary>The route accepts a document file or stream.</summary>
    File,
    /// <summary>The route accepts source text.</summary>
    Text,
    /// <summary>The route accepts an authenticated remote document identifier.</summary>
    RemoteResource,
    /// <summary>The route accepts an already materialized public document object.</summary>
    ObjectModel
}

/// <summary>Describes the primary fidelity contract of a conversion route.</summary>
public enum OfficeConversionFidelityKind {
    /// <summary>The destination preserves editable semantic structure where representable.</summary>
    Editable,
    /// <summary>The destination prioritizes fixed-layout visual output.</summary>
    FixedLayout,
    /// <summary>The destination projects normalized semantic content.</summary>
    Semantic
}

/// <summary>Describes how deeply a conversion route is proven beyond its output model.</summary>
public enum OfficeConversionSupportLevel {
    /// <summary>A bounded subset is implemented and tested; callers must review the documented limitations.</summary>
    Targeted,
    /// <summary>Representative business documents and result artifacts are covered by repeatable tests.</summary>
    Established,
    /// <summary>Complex fixtures, diagnostics, and visual or structural regression evidence cover the route.</summary>
    Advanced,
    /// <summary>Advanced coverage is supplemented by pinned independent-producer or reference-renderer comparisons.</summary>
    ReferenceVerified
}

/// <summary>Describes what a conversion route promises for text and font formatting.</summary>
public enum OfficeConversionTextFormattingKind {
    /// <summary>No route-specific text-formatting promise was supplied.</summary>
    Unspecified,
    /// <summary>The destination retains equivalent editable formatting where its native model can represent it.</summary>
    EditableEquivalent,
    /// <summary>The destination retains equivalent semantic formatting rather than source page geometry.</summary>
    SemanticEquivalent,
    /// <summary>The route preserves only the inline formatting supported by the source and destination syntax profiles.</summary>
    SyntaxSubset,
    /// <summary>The destination retains the rendered appearance through a fixed-layout document.</summary>
    FixedLayoutAppearance,
    /// <summary>The route reconstructs editable or semantic formatting from fixed-layout PDF evidence.</summary>
    ReconstructedFromFixedLayout,
    /// <summary>The destination retains rendered vector text and decoration attributes, not editable source semantics.</summary>
    VectorAppearance,
    /// <summary>The destination retains rendered pixels and cannot retain editable text or font semantics.</summary>
    FlattenedRaster,
    /// <summary>The format carries tabular values only and has no font or text-style model.</summary>
    DataOnly,
    /// <summary>The destination applies its own report styles to source values without retaining source formatting.</summary>
    GeneratedReport
}

/// <summary>One package-neutral conversion route exposed by OfficeIMO.</summary>
public sealed class OfficeConversionCapability {
    /// <summary>Creates a conversion capability using conservative support defaults.</summary>
    public OfficeConversionCapability(
        string id,
        string source,
        string target,
        OfficeConversionInputKind inputKind,
        IEnumerable<string> sourceExtensions,
        string targetExtension,
        string packageId,
        string api,
        string description,
        OfficeConversionFidelityKind fidelity,
        string resultContract,
        bool browserAvailable = false,
        bool agentDiscoverable = true)
        : this(
            id,
            source,
            target,
            inputKind,
            sourceExtensions,
            targetExtension,
            packageId,
            api,
            description,
            fidelity,
            resultContract,
            browserAvailable,
            agentDiscoverable,
            OfficeConversionSupportLevel.Targeted,
            "No route-specific evidence summary was supplied.",
            "Review the conversion report and package documentation before relying on unsupported constructs.") {
    }

    /// <summary>Creates a conversion capability with an explicit evidence-based support assessment.</summary>
    public OfficeConversionCapability(
        string id,
        string source,
        string target,
        OfficeConversionInputKind inputKind,
        IEnumerable<string> sourceExtensions,
        string targetExtension,
        string packageId,
        string api,
        string description,
        OfficeConversionFidelityKind fidelity,
        string resultContract,
        bool browserAvailable,
        bool agentDiscoverable,
        OfficeConversionSupportLevel supportLevel,
        string supportEvidence,
        string knownLimitations)
        : this(
            id,
            source,
            target,
            inputKind,
            sourceExtensions,
            targetExtension,
            packageId,
            api,
            description,
            fidelity,
            resultContract,
            browserAvailable,
            agentDiscoverable,
            supportLevel,
            supportEvidence,
            knownLimitations,
            OfficeConversionTextFormattingKind.Unspecified,
            null) {
    }

    /// <summary>Creates a conversion capability with an explicit evidence-based support and text-formatting assessment.</summary>
    public OfficeConversionCapability(
        string id,
        string source,
        string target,
        OfficeConversionInputKind inputKind,
        IEnumerable<string> sourceExtensions,
        string targetExtension,
        string packageId,
        string api,
        string description,
        OfficeConversionFidelityKind fidelity,
        string resultContract,
        bool browserAvailable,
        bool agentDiscoverable,
        OfficeConversionSupportLevel supportLevel,
        string supportEvidence,
        string knownLimitations,
        OfficeConversionTextFormattingKind textFormatting = OfficeConversionTextFormattingKind.Unspecified,
        string? textFormattingContract = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(target);
        ArgumentNullException.ThrowIfNull(sourceExtensions);
        ArgumentException.ThrowIfNullOrWhiteSpace(targetExtension);
        ArgumentException.ThrowIfNullOrWhiteSpace(packageId);
        ArgumentException.ThrowIfNullOrWhiteSpace(api);
        ArgumentException.ThrowIfNullOrWhiteSpace(description);
        ArgumentException.ThrowIfNullOrWhiteSpace(resultContract);

        string[] extensions = sourceExtensions
            .Select(NormalizeExtension)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        if (extensions.Length == 0) throw new ArgumentException("At least one source extension is required.", nameof(sourceExtensions));

        Id = id.Trim();
        Source = source.Trim();
        Target = target.Trim();
        InputKind = inputKind;
        SourceExtensions = new ReadOnlyCollection<string>(extensions);
        TargetExtension = NormalizeExtension(targetExtension);
        PackageId = packageId.Trim();
        Api = api.Trim();
        Description = description.Trim();
        Fidelity = fidelity;
        ResultContract = resultContract.Trim();
        BrowserAvailable = browserAvailable;
        AgentDiscoverable = agentDiscoverable;
        SupportLevel = supportLevel;
        SupportEvidence = string.IsNullOrWhiteSpace(supportEvidence)
            ? throw new ArgumentException("Support evidence cannot be empty.", nameof(supportEvidence))
            : supportEvidence.Trim();
        KnownLimitations = string.IsNullOrWhiteSpace(knownLimitations)
            ? throw new ArgumentException("Known limitations cannot be empty.", nameof(knownLimitations))
            : knownLimitations.Trim();
        TextFormatting = textFormatting;
        TextFormattingContract = string.IsNullOrWhiteSpace(textFormattingContract)
            ? "Preserves only text formatting representable by the destination; consult conversion diagnostics for approximations and omissions."
            : textFormattingContract!.Trim();
    }

    /// <summary>Gets the stable route identifier.</summary>
    public string Id { get; }
    /// <summary>Whether the route needs a raster codec explicitly registered by a .NET caller.</summary>
    public bool RequiresImageCodec => Id == "heic-pdf";
    /// <summary>Gets whether OfficeIMO.Workflows, the OfficeIMO.Tool CLI and its MCP server execute the route without a caller-registered adapter.</summary>
    public bool HostExecutable => OfficeConversionCapabilityCatalog.IsHostExecutable(Id);
    /// <summary>Gets the source format label.</summary>
    public string Source { get; }
    /// <summary>Gets the destination format label.</summary>
    public string Target { get; }
    /// <summary>Gets how the route accepts source content.</summary>
    public OfficeConversionInputKind InputKind { get; }
    /// <summary>Gets normalized accepted source extensions.</summary>
    public IReadOnlyList<string> SourceExtensions { get; }
    /// <summary>Gets the normalized destination extension.</summary>
    public string TargetExtension { get; }
    /// <summary>Gets the focused package that owns the adapter.</summary>
    public string PackageId { get; }
    /// <summary>Gets the representative public API.</summary>
    public string Api { get; }
    /// <summary>Gets the customer-facing route description.</summary>
    public string Description { get; }
    /// <summary>Gets the primary fidelity contract.</summary>
    public OfficeConversionFidelityKind Fidelity { get; }
    /// <summary>Gets the public result contract returned by the representative API.</summary>
    public string ResultContract { get; }
    /// <summary>Gets whether the route executes in the shipped browser converter.</summary>
    public bool BrowserAvailable { get; }
    /// <summary>Gets whether the route is advertised through agent capability discovery.</summary>
    public bool AgentDiscoverable { get; }
    /// <summary>Gets the depth of repeatable evidence behind the route.</summary>
    public OfficeConversionSupportLevel SupportLevel { get; }
    /// <summary>Gets a concise summary of the evidence supporting the assigned level.</summary>
    public string SupportEvidence { get; }
    /// <summary>Gets the important unsupported or intentionally simplified scope.</summary>
    public string KnownLimitations { get; }
    /// <summary>Gets the route's text and font formatting fidelity classification.</summary>
    public OfficeConversionTextFormattingKind TextFormatting { get; }
    /// <summary>Gets the explicit text and font formatting promise for the route.</summary>
    public string TextFormattingContract { get; }

    private static string NormalizeExtension(string extension) {
        ArgumentException.ThrowIfNullOrWhiteSpace(extension);
        string value = extension.Trim();
        return (value.StartsWith(".", StringComparison.Ordinal) ? value : "." + value).ToLowerInvariant();
    }
}

/// <summary>The shared OfficeIMO conversion route catalog used by packages, agents, and browser surfaces.</summary>
public static partial class OfficeConversionCapabilityCatalog {
    /// <summary>Gets the capability schema version.</summary>
    public const int SchemaVersion = 10;

    // The shared host route set. OfficeIMO.Workflows executes exactly these routes and the Tool CLI and MCP server
    // resolve conversions from it; host tests verify every id has an implementation.
    private static readonly HashSet<string> HostExecutableIds = new(StringComparer.OrdinalIgnoreCase) {
        "project-xml", "project-xlsx", "project-xml-mpp", "project-pdf", "project-html", "project-docx", "project-pptx",
        "doc-pdf", "txt-pdf", "docx-pdf", "xlsx-pdf", "pptx-pdf", "html-pdf", "markdown-pdf",
        "notebook-pdf", "notebook-markdown", "notebook-html", "notebook-docx", "notebook-source-ipynb", "notebook-source-pdf", "rtf-pdf", "xps-pdf", "djvu-pdf", "heic-pdf",
        "pdf-docx", "pdf-xlsx", "pdf-pptx", "pdf-html", "pdf-epub", "book-project-epub", "odg-pdf", "visio-pdf", "publisher-pdf", "chm-pdf", "chm-markdown", "chm-epub",
        "odt-pdf", "ods-pdf", "odp-pdf", "email-msg-eml", "email-pdf", "email-tnef-msg", "epub-pdf", "epub-epub", "markdown-docx", "html-docx", "rtf-docx",
        "docx-epub", "markdown-epub", "html-epub", "txt-epub", "rtf-epub", "odt-epub", "web-articles-epub", "epub-docx", "epub-html", "epub-azw3", "docx-azw3", "markdown-azw3", "html-azw3", "docx-odt", "odt-docx", "xlsx-ods", "ods-xlsx", "pptx-odp", "odp-pptx",
        "csv-xlsx", "xlsx-csv", "mdb-accdb", "accdb-mdb",
        "ebook-cb7-epub", "ebook-cb7-pdf", "ebook-cb7-html", "ebook-cb7-markdown", "ebook-cb7-cbz",
        "ebook-cbr-epub", "ebook-cbr-pdf", "ebook-cbr-html", "ebook-cbr-markdown", "ebook-cbr-cbz",
        "ebook-cbt-epub", "ebook-cbt-pdf", "ebook-cbt-html", "ebook-cbt-markdown", "ebook-cbt-cbz",
        "ebook-cbz-epub", "ebook-cbz-pdf", "ebook-cbz-html", "ebook-cbz-markdown",
        "ebook-fb2-docx", "ebook-fb2-epub", "ebook-fb2-pdf", "ebook-fb2-html", "ebook-fb2-markdown",
        "ebook-mobi-epub", "ebook-mobi-pdf", "ebook-mobi-html", "ebook-mobi-markdown"
    };

    internal static bool IsHostExecutable(string id) => HostExecutableIds.Contains(id);

    /// <summary>Gets all focused, public document-conversion routes in stable order.</summary>
    public static IReadOnlyList<OfficeConversionCapability> All { get; } =
        new ReadOnlyCollection<OfficeConversionCapability>(CreateRoutes());

    /// <summary>Gets the routes available in the shipped WebAssembly converter.</summary>
    public static IReadOnlyList<OfficeConversionCapability> BrowserRoutes { get; } =
        new ReadOnlyCollection<OfficeConversionCapability>(All.Where(static route => route.BrowserAvailable).ToArray());

    /// <summary>Gets the routes advertised by agent discovery.</summary>
    public static IReadOnlyList<OfficeConversionCapability> AgentRoutes { get; } =
        new ReadOnlyCollection<OfficeConversionCapability>(All.Where(static route => route.AgentDiscoverable).ToArray());

    /// <summary>Finds a route by its stable id.</summary>
    public static OfficeConversionCapability? Find(string? id) =>
        string.IsNullOrWhiteSpace(id)
            ? null
            : All.FirstOrDefault(route => string.Equals(route.Id, id!.Trim(), StringComparison.OrdinalIgnoreCase));

    private static readonly string[] CompoundSourceExtensions = All.Where(static route => route.HostExecutable).SelectMany(static route => route.SourceExtensions)
        .Where(extension => extension.IndexOf('.', 1) >= 0).Distinct(StringComparer.OrdinalIgnoreCase)
        .OrderByDescending(extension => extension.Length).ToArray();

    internal static string GetSourceExtension(string? name) {
        if (string.IsNullOrEmpty(name)) return string.Empty;
        foreach (string extension in CompoundSourceExtensions)
            if (name!.EndsWith(extension, StringComparison.OrdinalIgnoreCase)) return extension;
        return Path.GetExtension(name!) ?? string.Empty;
    }

    /// <summary>Returns routes that accept the supplied source extension.</summary>
    public static IReadOnlyList<OfficeConversionCapability> FindBySourceExtension(string extension) {
        string normalized = NormalizeExtension(extension);
        return All.Where(route => route.SourceExtensions.Contains(normalized, StringComparer.OrdinalIgnoreCase)).ToArray();
    }

    /// <summary>Formats the conversion routes as a deterministic Markdown reference.</summary>
    public static string ToMarkdown() {
        var markdown = new StringBuilder();
        markdown.AppendLine("# OfficeIMO conversion routes");
        markdown.AppendLine();
        markdown.AppendLine("Use this table to find the focused package, output model, proven support level, known limits, and result type for a source-to-target conversion.");
        markdown.AppendLine();
        markdown.AppendLine("Hosts marks routes that OfficeIMO.Workflows, the `officeimo convert` command and the `officeimo_convert` MCP tool execute without registering an adapter.");
        markdown.AppendLine();
        markdown.Append("Schema version: ").Append(SchemaVersion).AppendLine();
        markdown.AppendLine();
        markdown.AppendLine("| Route | Source | Target | Package | Output model | Text formatting | Typography contract | Support | Evidence | Known limits | Browser | Hosts | API | Result type | What it does |");
        markdown.AppendLine("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |");
        foreach (OfficeConversionCapability route in All) {
            markdown.Append("| ").Append(EscapeMarkdown(route.Id))
                .Append(" | ").Append(EscapeMarkdown(route.Source))
                .Append(" | ").Append(EscapeMarkdown(route.Target))
                .Append(" | ").Append(EscapeMarkdown(route.PackageId))
                .Append(" | ").Append(route.Fidelity)
                .Append(" | ").Append(route.TextFormatting)
                .Append(" | ").Append(EscapeMarkdown(route.TextFormattingContract))
                .Append(" | ").Append(route.SupportLevel)
                .Append(" | ").Append(EscapeMarkdown(route.SupportEvidence))
                .Append(" | ").Append(EscapeMarkdown(route.KnownLimitations))
                .Append(" | ").Append(route.BrowserAvailable ? "Yes" : "No")
                .Append(" | ").Append(route.HostExecutable ? "Yes" : "No")
                .Append(" | `").Append(EscapeMarkdown(route.Api)).Append("`")
                .Append(" | ").Append(EscapeMarkdown(route.ResultContract))
                .Append(" | ").Append(EscapeMarkdown(route.Description)).AppendLine(" |");
        }
        return markdown.ToString().Replace("\r\n", "\n").Replace("\r", "\n");
    }

    /// <summary>Serializes the shared route contract as deterministic JSON.</summary>
    public static string ToJson(bool indented = true) {
        string newline = indented ? "\n" : string.Empty;
        string i1 = indented ? "  " : string.Empty;
        string i2 = indented ? "    " : string.Empty;
        string i3 = indented ? "      " : string.Empty;
        var json = new StringBuilder();
        json.Append('{').Append(newline)
            .Append(i1).Append("\"schemaVersion\":").Append(SchemaVersion).Append(',').Append(newline)
            .Append(i1).Append("\"routes\": [").Append(newline);
        for (int index = 0; index < All.Count; index++) {
            OfficeConversionCapability route = All[index];
            json.Append(i2).Append('{').Append(newline)
                .Append(i3).Append("\"id\":\"").Append(EscapeJson(route.Id)).Append("\",").Append(newline)
                .Append(i3).Append("\"source\":\"").Append(EscapeJson(route.Source)).Append("\",").Append(newline)
                .Append(i3).Append("\"target\":\"").Append(EscapeJson(route.Target)).Append("\",").Append(newline)
                .Append(i3).Append("\"inputKind\":\"").Append(route.InputKind).Append("\",").Append(newline)
                .Append(i3).Append("\"sourceExtensions\":[");
            for (int extensionIndex = 0; extensionIndex < route.SourceExtensions.Count; extensionIndex++) {
                if (extensionIndex > 0) json.Append(',');
                if (indented) json.Append(' ');
                json.Append('"').Append(EscapeJson(route.SourceExtensions[extensionIndex])).Append('"');
            }
            if (indented && route.SourceExtensions.Count > 0) json.Append(' ');
            json.Append("],").Append(newline)
                .Append(i3).Append("\"targetExtension\":\"").Append(EscapeJson(route.TargetExtension)).Append("\",").Append(newline)
                .Append(i3).Append("\"packageId\":\"").Append(EscapeJson(route.PackageId)).Append("\",").Append(newline)
                .Append(i3).Append("\"api\":\"").Append(EscapeJson(route.Api)).Append("\",").Append(newline)
                .Append(i3).Append("\"description\":\"").Append(EscapeJson(route.Description)).Append("\",").Append(newline)
                .Append(i3).Append("\"fidelity\":\"").Append(route.Fidelity).Append("\",").Append(newline)
                .Append(i3).Append("\"textFormatting\":\"").Append(route.TextFormatting).Append("\",").Append(newline)
                .Append(i3).Append("\"textFormattingContract\":\"").Append(EscapeJson(route.TextFormattingContract)).Append("\",").Append(newline)
                .Append(i3).Append("\"supportLevel\":\"").Append(route.SupportLevel).Append("\",").Append(newline)
                .Append(i3).Append("\"supportEvidence\":\"").Append(EscapeJson(route.SupportEvidence)).Append("\",").Append(newline)
                .Append(i3).Append("\"knownLimitations\":\"").Append(EscapeJson(route.KnownLimitations)).Append("\",").Append(newline)
                .Append(i3).Append("\"resultContract\":\"").Append(EscapeJson(route.ResultContract)).Append("\",").Append(newline)
                .Append(i3).Append("\"browserAvailable\":").Append(route.BrowserAvailable ? "true" : "false").Append(',').Append(newline)
                .Append(i3).Append("\"agentDiscoverable\":").Append(route.AgentDiscoverable ? "true" : "false").Append(',').Append(newline)
                .Append(i3).Append("\"hostExecutable\":").Append(route.HostExecutable ? "true" : "false");
            if (route.RequiresImageCodec)
                json.Append(',').Append(newline).Append(i3).Append("\"requiresImageCodec\":true");
            json.Append(newline).Append(i2).Append('}');
            if (index + 1 < All.Count) json.Append(',');
            json.Append(newline);
        }
        json.Append(i1).Append(']').Append(newline).Append('}');
        return json.ToString();
    }

    private static OfficeConversionCapability[] CreateRoutes() {
        string[] notebookSources = [".qmd", ".rmd", ".deepnote", ".zpln"];
        var routes = new List<OfficeConversionCapability> {
        new OfficeConversionCapability(
            "heic-pdf", "HEIC", "PDF", OfficeConversionInputKind.File,
            new[] { ".heic", ".heif", ".hif" }, ".pdf", "OfficeIMO.Pdf",
            "PdfImageConverterExtensions.ToPdf(sources, options)",
            "Compose a HEIC/HEIF primary image as a PDF page through a raster codec explicitly registered by the .NET caller.",
            OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport",
            browserAvailable: false, agentDiscoverable: false,
            supportLevel: OfficeConversionSupportLevel.Targeted,
            supportEvidence: "CC0 HEIC fixtures exercise native composition and PDF output; consumer tests verify extension routing, PNG insertion and structured codec-unavailable diagnostics.",
            knownLimitations: "Opt-in .NET library route requiring a registered codec: OfficeIMO.Drawing.ImageIO on macOS/iOS, or a caller-supplied IOfficeRasterImageCodec elsewhere. PowerShell, Tool and Studio do not supply a codec. The repository stays COM-free and bundles no HEVC decoder. The SDR primary image is retained; HDR gain maps and depth are not projected.",
            textFormatting: OfficeConversionTextFormattingKind.FixedLayoutAppearance,
            textFormattingContract: "The source is a raster image; PDF output preserves its supported pixels as a fixed-layout page without adding searchable or editable text."),
        Route("ebook-mobi-epub", "Mobipocket and Kindle", "EPUB", OfficeConversionInputKind.File, new[] { ".mobi", ".prc", ".pdb", ".azw", ".azw3" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Mobipocket and Kindle content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-mobi-pdf", "Mobipocket and Kindle", "PDF", OfficeConversionInputKind.File, new[] { ".mobi", ".prc", ".pdb", ".azw", ".azw3" }, ".pdf", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Mobipocket and Kindle content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-mobi-html", "Mobipocket and Kindle", "HTML", OfficeConversionInputKind.File, new[] { ".mobi", ".prc", ".pdb", ".azw", ".azw3" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Mobipocket and Kindle content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-mobi-markdown", "Mobipocket and Kindle", "Markdown", OfficeConversionInputKind.File, new[] { ".mobi", ".prc", ".pdb", ".azw", ".azw3" }, ".md", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Mobipocket and Kindle content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("email-pdf", "Email", "PDF", OfficeConversionInputKind.File, new[] { ".eml", ".msg", ".oft", ".tnef" }, ".pdf", "OfficeIMO", "OfficeConverter.Convert(source, destination, options)", "Render the message header, sanitized body, inline images and attachment list into searchable PDF through the HTML engine; the TextOnly profile writes the Reader text projection.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("epub-epub", "EPUB", "EPUB", OfficeConversionInputKind.File, new[] { ".epub" }, ".epub", "OfficeIMO.Epub", "OfficeConverter.Convert(source, destination, options)", "Write a separate EPUB copy with an optional Kobo, Send to Kindle or e-ink reader profile.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("epub-azw3", "EPUB", "AZW3", OfficeConversionInputKind.File, new[] { ".epub" }, ".azw3", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Write an unencrypted standalone Kindle Format 8 ebook for USB delivery.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("docx-azw3", "DOCX", "AZW3", OfficeConversionInputKind.File, new[] { ".docx" }, ".azw3", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Project the static final view of a DOCX manuscript to reflowable Kindle Format 8.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport", expandModernOfficeFamily: false),
        Route("markdown-azw3", "Markdown", "AZW3", OfficeConversionInputKind.File, new[] { ".md", ".markdown" }, ".azw3", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish a Markdown manuscript as reflowable Kindle Format 8.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("html-azw3", "HTML", "AZW3", OfficeConversionInputKind.File, new[] { ".html", ".htm" }, ".azw3", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish an HTML manuscript as reflowable Kindle Format 8.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("epub-pdf", "EPUB", "PDF", OfficeConversionInputKind.File, new[] { ".epub" }, ".pdf", "OfficeIMO", "OfficeConverter.Convert(source, destination, options)", "Render styled EPUB chapters in spine order into searchable PDF with a navigation outline and chapter diagnostics. The TextOnly profile uses the Reader text projection.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("reader-visio-pdf", "Visio", "PDF", OfficeConversionInputKind.File, new[] { ".vsdx", ".vstx", ".vssx", ".vsdm", ".vstm", ".vssm", ".vdx", ".vsx", ".vtx", ".vsd", ".vss", ".vst" }, ".pdf", "OfficeIMO", "OfficeConverter.Convert(source, destination, options)", "Project Visio semantic content and preview policy into searchable PDF, with explicit fallback evidence.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("doc-pdf", "DOC", "PDF", OfficeConversionInputKind.File, new[] { ".doc", ".dot" }, ".pdf", "OfficeIMO", "OfficeConverter.Convert(sourcePath, destinationPath, options)", "Convert supported binary Word documents to PDF with import and rendering evidence.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("txt-pdf", "Plain text", "PDF", OfficeConversionInputKind.Text, new[] { ".txt" }, ".pdf", "OfficeIMO", "OfficeConverter.Convert(sourcePath, destinationPath, options)", "Render literal text with explicit decoding, tab columns and page limits.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbz-epub", "Comic book ZIP", "EPUB", OfficeConversionInputKind.File, new[] { ".cbz" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book ZIP content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbz-pdf", "Comic book ZIP", "PDF", OfficeConversionInputKind.File, new[] { ".cbz" }, ".pdf", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book ZIP content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbz-html", "Comic book ZIP", "HTML", OfficeConversionInputKind.File, new[] { ".cbz" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book ZIP content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cbz-markdown", "Comic book ZIP", "Markdown", OfficeConversionInputKind.File, new[] { ".cbz" }, ".md", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book ZIP content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cb7-epub", "Comic book 7z", "EPUB", OfficeConversionInputKind.File, new[] { ".cb7" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book 7z content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbr-epub", "Comic book RAR 5", "EPUB", OfficeConversionInputKind.File, new[] { ".cbr" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book RAR 5 content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cb7-pdf", "Comic book 7z", "PDF", OfficeConversionInputKind.File, new[] { ".cb7" }, ".pdf", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book 7z content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbr-pdf", "Comic book RAR 5", "PDF", OfficeConversionInputKind.File, new[] { ".cbr" }, ".pdf", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book RAR 5 content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cb7-html", "Comic book 7z", "HTML", OfficeConversionInputKind.File, new[] { ".cb7" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book 7z content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cbr-html", "Comic book RAR 5", "HTML", OfficeConversionInputKind.File, new[] { ".cbr" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book RAR 5 content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cb7-markdown", "Comic book 7z", "Markdown", OfficeConversionInputKind.File, new[] { ".cb7" }, ".md", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book 7z content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cbr-markdown", "Comic book RAR 5", "Markdown", OfficeConversionInputKind.File, new[] { ".cbr" }, ".md", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported Comic book RAR 5 content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cbt-epub", "Comic book TAR", "EPUB", OfficeConversionInputKind.File, new[] { ".cbt" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert a TAR comic into a fixed-layout EPUB with its cover and bookmarks.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbt-pdf", "Comic book TAR", "PDF", OfficeConversionInputKind.File, new[] { ".cbt" }, ".pdf", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert a TAR comic into a PDF using each source page's canvas.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbt-html", "Comic book TAR", "HTML", OfficeConversionInputKind.File, new[] { ".cbt" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export a TAR comic as standalone HTML with its ordered images and bookmarks.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cbt-markdown", "Comic book TAR", "Markdown", OfficeConversionInputKind.File, new[] { ".cbt" }, ".md", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export a TAR comic as Markdown with its ordered images and publication metadata.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-cbt-cbz", "Comic book TAR", "Comic book ZIP", OfficeConversionInputKind.File, new[] { ".cbt" }, ".cbz", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export a TAR comic as CBZ with the original page bytes and valid ComicInfo metadata.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cb7-cbz", "Comic book 7z", "Comic book ZIP", OfficeConversionInputKind.File, new[] { ".cb7" }, ".cbz", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export a supported 7z comic as CBZ with the original page bytes and valid ComicInfo metadata.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-cbr-cbz", "Comic book RAR 5", "Comic book ZIP", OfficeConversionInputKind.File, new[] { ".cbr" }, ".cbz", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export a supported RAR 5 comic as CBZ with the original page bytes and valid ComicInfo metadata.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("djvu-pdf", "DjVu", "PDF", OfficeConversionInputKind.File, new[] { ".djvu", ".djv" }, ".pdf", "OfficeIMO.DjVu.Pdf", "DjVuDocument.Load(stream).SaveAsPdf(output, options)", "Convert scanned pages with source physical size, stored searchable text and navigation, with explicit fidelity reports.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("xps-pdf", "XPS/OpenXPS", "PDF", OfficeConversionInputKind.File, new[] { ".xps", ".oxps" }, ".pdf", "OfficeIMO.Xps.Pdf", "XpsDocument.Load(stream).SaveAsPdf(output, options)", "Preserve supported native page paint, searchable Unicode, reading order and navigation in PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-fb2-epub", "FictionBook 2", "EPUB", OfficeConversionInputKind.File, new[] { ".fb2", ".fb2.zip" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported FictionBook 2 content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-fb2-pdf", "FictionBook 2", "PDF", OfficeConversionInputKind.File, new[] { ".fb2", ".fb2.zip" }, ".pdf", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported FictionBook 2 content with a fidelity report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ebook-fb2-docx", "FictionBook 2", "DOCX", OfficeConversionInputKind.File, new[] { ".fb2", ".fb2.zip" }, ".docx", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported FictionBook 2 content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-fb2-html", "FictionBook 2", "HTML", OfficeConversionInputKind.File, new[] { ".fb2", ".fb2.zip" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported FictionBook 2 content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("ebook-fb2-markdown", "FictionBook 2", "Markdown", OfficeConversionInputKind.File, new[] { ".fb2", ".fb2.zip" }, ".md", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Convert supported FictionBook 2 content with a fidelity report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("chm-pdf", "Compiled HTML Help", "PDF", OfficeConversionInputKind.File, new[] { ".chm" }, ".pdf", "OfficeIMO.Chm.Pdf", "ChmDocument.Load(stream).SaveAsPdf(output, options)", "Render selected help topics independently with embedded resources and explicit fidelity evidence.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("chm-markdown", "Compiled HTML Help", "Markdown", OfficeConversionInputKind.File, new[] { ".chm" }, ".md", "OfficeIMO.Chm.Markdown", "ChmDocument.Load(stream).SaveAsMarkdown(output, options)", "Recover a linked topic book through the canonical HTML-to-Markdown engine.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("chm-epub", "Compiled HTML Help", "EPUB", OfficeConversionInputKind.File, new[] { ".chm" }, ".epub", "OfficeIMO.Chm.Epub", "ChmDocument.Load(stream).SaveAsEpub(output, options)", "Publish selected topics and embedded resources as a reflowable EPUB with contents hierarchy and conversion reports.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("word-xml-docx", "Word XML", "DOCX", OfficeConversionInputKind.File, new[] { ".xml" }, ".docx", "OfficeIMO", "OfficeConverter.Convert(source, destination, options)", "Convert a plain Word Flat OPC or supported Word 2003 XML document to editable DOCX.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("spreadsheet-xml-xlsx", "XML Spreadsheet 2003", "XLSX", OfficeConversionInputKind.File, new[] { ".xml" }, ".xlsx", "OfficeIMO", "OfficeConverter.Convert(source, destination, options)", "Convert XML Spreadsheet 2003 cells, workbook structure and supported styles to editable XLSX.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("docx-pdf", "DOCX", "PDF", OfficeConversionInputKind.File, new[] { ".docx", ".docm", ".dotx", ".dotm" }, ".pdf", "OfficeIMO.Word.Pdf", "WordDocument.Load(stream).SaveAsPdf(output, options)", "Convert a Word document into a fixed-layout PDF with diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport", browser: true),
        Route("xlsx-pdf", "XLSX", "PDF", OfficeConversionInputKind.File, new[] { ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam" }, ".pdf", "OfficeIMO.Excel.Pdf", "ExcelDocument.Load(stream).SaveAsPdf(output, options)", "Render workbook sheets with layout and conversion diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport", browser: true),
        Route("pptx-pdf", "PPTX", "PDF", OfficeConversionInputKind.File, new[] { ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppam" }, ".pdf", "OfficeIMO.PowerPoint.Pdf", "PowerPointDocument.Load(stream).SaveAsPdf(output, options)", "Render presentation slides into a fixed-layout PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport", browser: true),
        Route("html-pdf", "HTML", "PDF", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".pdf", "OfficeIMO.Html.Pdf", "HtmlConversionDocument.Parse(html).SaveAsPdf(output, options)", "Render bounded HTML and CSS into a tagged PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport", browser: true),
        Route("book-project-epub", "Book project", "EPUB", OfficeConversionInputKind.File, new[] { ".oibook" }, ".epub", "OfficeIMO.Workflows", "BookProject.LoadProject(bytes).SaveAsEpub(output, options)", "Export a reviewed book project through the EPUB owner, retaining its publication and fidelity evidence.", OfficeConversionFidelityKind.Semantic, "EpubSaveReport"),
        Route("html-epub", "HTML", "EPUB", OfficeConversionInputKind.File, new[] { ".html", ".htm" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Package a static HTML manuscript and its bounded assets into a reflowable EPUB with chapter navigation.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        new OfficeConversionCapability(
            "web-articles-epub", "Web article list", "EPUB", OfficeConversionInputKind.File,
            new[] { ".webarticles" }, ".epub", "OfficeIMO.Workflows",
            "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)",
            "Capture an ordered list of HTTP(S) articles as one reflowable EPUB with chapter navigation and source attribution.",
            OfficeConversionFidelityKind.Semantic, "OfficeConversionReport",
            browserAvailable: false, agentDiscoverable: false,
            supportLevel: OfficeConversionSupportLevel.Targeted,
            supportEvidence: "Offline article fixtures cover static extraction, metadata, bounded image collection, chapter order and navigation. The EPUBCheck lane validates a multi-article publication.",
            knownLimitations: "Heuristic extraction from static HTML. Reader Web limits apply to retrieval. PNG, JPEG and GIF images are supported. Skipped resources are reported. Script-rendered content, site styling and interactive media are outside the profile.",
            textFormatting: OfficeConversionTextFormattingKind.SemanticEquivalent,
            textFormattingContract: "Keeps reflowable article headings, paragraphs, links and other supported semantic markup."),
        Route("markdown-epub", "Markdown", "EPUB", OfficeConversionInputKind.File, new[] { ".md", ".markdown" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish Markdown with front matter, headings and bounded assets as a reflowable EPUB.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("docx-epub", "DOCX", "EPUB", OfficeConversionInputKind.File, new[] { ".docx" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish the static final view of a DOCX manuscript as a reflowable EPUB with the Word projection's fidelity findings.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport", expandModernOfficeFamily: false),
        Route("txt-epub", "Plain text", "EPUB", OfficeConversionInputKind.File, new[] { ".txt" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish plain text as reflowable EPUB with Unicode detection and inferred paragraphs and chapters.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("rtf-epub", "RTF", "EPUB", OfficeConversionInputKind.File, new[] { ".rtf" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish an RTF manuscript as reflowable EPUB with source conversion diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("odt-epub", "ODT", "EPUB", OfficeConversionInputKind.File, new[] { ".odt" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Publish an OpenDocument Text manuscript as reflowable EPUB with source conversion diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("epub-docx", "EPUB", "DOCX", OfficeConversionInputKind.File, new[] { ".epub" }, ".docx", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export EPUB chapters, headings, notes, supported images and links to editable Word.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("epub-html", "EPUB", "HTML", OfficeConversionInputKind.File, new[] { ".epub" }, ".html", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Export EPUB chapters, linked notes and supported images to one self-contained static HTML document.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("markdown-html", "Markdown", "HTML", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".html", "OfficeIMO.Markdown", "MarkdownDocument.Parse(markdown).SaveAsHtml(output, options)", "Render typed Markdown through an explicit safe HTML profile.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport", browser: true),
        Route("html-markdown", "HTML", "Markdown", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".md", "OfficeIMO.Markdown.Html", "HtmlConversionDocument.Parse(html).SaveAsMarkdown(output, options)", "Project HTML into portable Markdown with explicit resource and loss policy.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport", browser: true),
        Route("markdown-pptx", "Markdown", "PowerPoint", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".pptx", "OfficeIMO.Workflows", "MarkdownPowerPointConverterExtensions.SaveAsPowerPoint(markdown, output, options)", "Compose Markdown outlines into editable native slides with notes, front matter and loss diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("markdown-docx", "Markdown", "DOCX", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".docx", "OfficeIMO.Word.Markdown", "MarkdownDocument.Parse(markdown).SaveAsWord(output, options)", "Create an editable Word document from typed Markdown.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport", browser: true),
        Route("docx-html", "DOCX", "HTML", OfficeConversionInputKind.File, new[] { ".docx" }, ".html", "OfficeIMO.Word.Html", "WordDocument.Load(stream).SaveAsHtml(output, options)", "Project a Word document into reviewable HTML.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("docx-markdown", "DOCX", "Markdown", OfficeConversionInputKind.File, new[] { ".docx" }, ".md", "OfficeIMO.Word.Markdown", "WordDocument.Load(stream).SaveAsMarkdown(output, options)", "Convert a Word document into portable Markdown for editing, publishing, or version control.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("docx-odt", "DOCX", "ODT", OfficeConversionInputKind.File, new[] { ".docx" }, ".odt", "OfficeIMO.Word.OpenDocument", "WordDocument.Load(stream).SaveAsOdt(output, options)", "Convert editable Word content to OpenDocument Text.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("odt-docx", "ODT", "DOCX", OfficeConversionInputKind.File, new[] { ".odt", ".fodt" }, ".docx", "OfficeIMO.Word.OpenDocument", "OdtDocument.Load(stream).SaveAsWord(output, options)", "Convert OpenDocument Text into an editable Word document.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("docx-rtf", "DOCX", "RTF", OfficeConversionInputKind.File, new[] { ".docx" }, ".rtf", "OfficeIMO.Word.Rtf", "WordDocument.Load(stream).SaveAsRtf(output, options)", "Convert editable Word content to semantic RTF.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("rtf-docx", "RTF", "DOCX", OfficeConversionInputKind.File, new[] { ".rtf" }, ".docx", "OfficeIMO.Word.Rtf", "RtfDocument.Load(stream, readOptions).SaveAsWord(output, options)", "Convert bounded RTF into an editable Word document while retaining read and conversion diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("xlsx-html", "XLSX", "HTML", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".html", "OfficeIMO.Excel.Html", "ExcelDocument.Load(stream).SaveAsHtml(output, options)", "Project workbook content into reviewable HTML.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xlsx-ods", "XLSX", "ODS", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".ods", "OfficeIMO.Excel.OpenDocument", "ExcelDocument.Load(stream).SaveAsOds(output, options)", "Convert an editable workbook to OpenDocument Spreadsheet.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("ods-xlsx", "ODS", "XLSX", OfficeConversionInputKind.File, new[] { ".ods", ".fods" }, ".xlsx", "OfficeIMO.Excel.OpenDocument", "OdsDocument.Load(stream).SaveAsExcel(output, options)", "Convert OpenDocument Spreadsheet into an editable workbook.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("pptx-html", "PPTX", "HTML", OfficeConversionInputKind.File, new[] { ".pptx" }, ".html", "OfficeIMO.PowerPoint.Html", "PowerPointDocument.Load(stream).SaveAsHtml(output, options)", "Project presentation slides into reviewable HTML.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("pptx-odp", "PPTX", "ODP", OfficeConversionInputKind.File, new[] { ".pptx" }, ".odp", "OfficeIMO.PowerPoint.OpenDocument", "PowerPointDocument.Load(stream).SaveAsOdp(output, options)", "Convert an editable presentation to OpenDocument Presentation.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("odp-pptx", "ODP", "PPTX", OfficeConversionInputKind.File, new[] { ".odp", ".fodp" }, ".pptx", "OfficeIMO.PowerPoint.OpenDocument", "OdpDocument.Load(stream).SaveAsPowerPoint(output, options)", "Convert OpenDocument Presentation into an editable presentation.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("markdown-pdf", "Markdown", "PDF", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".pdf", "OfficeIMO.Markdown.Pdf", "MarkdownDocument.Parse(markdown).SaveAsPdf(output, options)", "Render Markdown into PDF with structured conversion warnings.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("notebook-pdf", "Jupyter Notebook", "PDF", OfficeConversionInputKind.File, new[] { ".ipynb" }, ".pdf", "OfficeIMO.Jupyter.Pdf", "JupyterDocument.Load(stream).SaveAsPdf(output, options)", "Render notebook cells and saved outputs into a paginated PDF with fidelity diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport", browser: true),
        Route("notebook-markdown", "Jupyter Notebook", "Markdown", OfficeConversionInputKind.File, new[] { ".ipynb" }, ".md", "OfficeIMO.Jupyter.Markdown", "JupyterDocument.Load(stream).ToMarkdown(options)", "Project notebook cells and supported saved outputs into typed Markdown.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("notebook-html", "Jupyter Notebook", "HTML", OfficeConversionInputKind.File, new[] { ".ipynb" }, ".html", "OfficeIMO.Jupyter.Html", "JupyterDocument.Load(stream).SaveAsHtml(output, options)", "Export notebook cells and supported saved outputs into standalone HTML.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("notebook-docx", "Jupyter Notebook", "DOCX", OfficeConversionInputKind.File, new[] { ".ipynb" }, ".docx", "OfficeIMO.Jupyter.Word", "JupyterDocument.Load(stream).SaveAsWord(output, options)", "Export notebook cells and supported saved outputs into an editable Word document.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("notebook-source-ipynb", "Notebook source", "Jupyter Notebook", OfficeConversionInputKind.File, notebookSources, ".ipynb", "OfficeIMO.Jupyter.Import", "JupyterImporter.Load(stream, format).Save(output)", "Import notebook source and saved results into an editable Jupyter notebook.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("notebook-source-pdf", "Notebook source", "PDF", OfficeConversionInputKind.File, notebookSources, ".pdf", "OfficeIMO.Jupyter.Import", "OfficeConverter.Convert(source, destination, options)", "Import notebook source and render supported saved content to PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("rtf-markdown", "RTF", "Markdown", OfficeConversionInputKind.File, new[] { ".rtf" }, ".md", "OfficeIMO.Rtf.Markdown", "RtfDocument.Load(stream, readOptions).SaveAsMarkdown(output, options)", "Project bounded RTF into portable Markdown.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("rtf-pdf", "RTF", "PDF", OfficeConversionInputKind.File, new[] { ".rtf" }, ".pdf", "OfficeIMO.Rtf.Pdf", "RtfDocument.Load(stream).SaveAsPdf(output, options)", "Render bounded RTF into a fixed-layout PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("markdown-rtf", "Markdown", "RTF", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".rtf", "OfficeIMO.Rtf.Markdown", "MarkdownDocument.Parse(markdown).SaveAsRtf(output, options)", "Convert typed Markdown into semantic RTF with loss diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("html-docx", "HTML", "DOCX", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".docx", "OfficeIMO.Word.Html", "HtmlConversionDocument.Parse(html).SaveAsWord(output, options)", "Convert bounded HTML into an editable Word document.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("html-xlsx", "HTML", "XLSX", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".xlsx", "OfficeIMO.Excel.Html", "HtmlConversionDocument.Parse(html).SaveAsExcel(output, options)", "Convert bounded HTML tables and content into an editable workbook.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("html-pptx", "HTML", "PPTX", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".pptx", "OfficeIMO.PowerPoint.Html", "HtmlConversionDocument.Parse(html).SaveAsPowerPoint(output, options)", "Convert bounded HTML into an editable presentation.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("html-rtf", "HTML", "RTF", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".rtf", "OfficeIMO.Html.Rtf", "HtmlConversionDocument.Parse(html).SaveAsRtf(output, options)", "Convert bounded HTML into semantic RTF.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("rtf-html", "RTF", "HTML", OfficeConversionInputKind.File, new[] { ".rtf" }, ".html", "OfficeIMO.Html.Rtf", "RtfDocument.Load(stream, readOptions).SaveAsHtml(output, options)", "Render bounded RTF through an explicit safe HTML profile.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("asciidoc-markdown", "AsciiDoc", "Markdown", OfficeConversionInputKind.Text, new[] { ".adoc", ".asciidoc", ".txt" }, ".md", "OfficeIMO.AsciiDoc.Markdown", "AsciiDocDocument.Parse(source).ToMarkdown(options)", "Project AsciiDoc into typed Markdown with diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("markdown-asciidoc", "Markdown", "AsciiDoc", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".adoc", "OfficeIMO.AsciiDoc.Markdown", "MarkdownDocument.Parse(markdown).ToAsciiDoc(options)", "Project typed Markdown into canonical AsciiDoc with diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("asciidoc-pdf", "AsciiDoc", "PDF", OfficeConversionInputKind.Text, new[] { ".adoc", ".asciidoc", ".txt" }, ".pdf", "OfficeIMO.AsciiDoc.Pdf", "AsciiDocDocument.Parse(source).SaveAsPdf(output, options)", "Render bounded AsciiDoc into a fixed-layout PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("latex-markdown", "LaTeX", "Markdown", OfficeConversionInputKind.Text, new[] { ".tex", ".latex", ".txt" }, ".md", "OfficeIMO.Latex.Markdown", "LatexDocument.Parse(source).ToMarkdown(options)", "Project LaTeX into typed Markdown with diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("markdown-latex", "Markdown", "LaTeX", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".tex", "OfficeIMO.Latex.Markdown", "MarkdownDocument.Parse(markdown).ToLatex(options)", "Project typed Markdown into canonical LaTeX with diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("latex-pdf", "LaTeX", "PDF", OfficeConversionInputKind.Text, new[] { ".tex", ".latex", ".txt" }, ".pdf", "OfficeIMO.Latex.Pdf", "LatexDocument.Parse(source).SaveAsPdf(output, options)", "Render bounded LaTeX into a fixed-layout PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("onenote-html", "OneNote", "HTML", OfficeConversionInputKind.File, new[] { ".one", ".onepkg", ".onetoc2" }, ".html", "OfficeIMO.OneNote.Html", "section.SaveAsHtml(output, options)", "Project a OneNote section into reviewable HTML.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("html-onenote", "HTML", "OneNote", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".one", "OfficeIMO.OneNote.Html", "HtmlConversionDocument.Parse(html).ToOneNoteSection(options)", "Convert bounded HTML into an editable OneNote section model.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("onenote-markdown", "OneNote", "Markdown", OfficeConversionInputKind.File, new[] { ".one", ".onepkg", ".onetoc2" }, ".md", "OfficeIMO.OneNote.Markdown", "section.SaveAsMarkdown(output, options)", "Project a OneNote section into typed Markdown.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("onenote-pdf", "OneNote", "PDF", OfficeConversionInputKind.File, new[] { ".one", ".onepkg", ".onetoc2" }, ".pdf", "OfficeIMO.OneNote.Pdf", "section.SaveAsPdf(output, options)", "Render a OneNote section as semantic PDF, or as visual vector pages with Mode = VisualPages.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("odt-pdf", "ODT", "PDF", OfficeConversionInputKind.File, new[] { ".odt", ".fodt" }, ".pdf", "OfficeIMO.OpenDocument.Odt.Pdf", "OdtDocument.Load(stream).SaveAsPdf(output, options)", "Render OpenDocument Text into a fixed-layout PDF with source diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("ods-pdf", "ODS", "PDF", OfficeConversionInputKind.File, new[] { ".ods", ".fods" }, ".pdf", "OfficeIMO.OpenDocument.Ods.Pdf", "OdsDocument.Load(stream).SaveAsPdf(output, options)", "Render an OpenDocument spreadsheet into a fixed-layout PDF with source diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("odp-pdf", "ODP", "PDF", OfficeConversionInputKind.File, new[] { ".odp", ".fodp" }, ".pdf", "OfficeIMO.OpenDocument.Odp.Pdf", "OdpDocument.Load(stream).SaveAsPdf(output, options)", "Render an OpenDocument presentation into a fixed-layout PDF with source diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("pdf-docx", "PDF", "DOCX", OfficeConversionInputKind.File, new[] { ".pdf" }, ".docx", "OfficeIMO.Pdf.Word", "PdfDocument.Load(stream).SaveAsWord(output, options)", "Import PDF content as editable Word objects or rendered page images with diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport", browser: true),
        Route("pdf-xlsx", "PDF", "XLSX", OfficeConversionInputKind.File, new[] { ".pdf" }, ".xlsx", "OfficeIMO.Pdf.Excel", "PdfDocument.Load(stream).SaveAsExcel(output, options)", "Import detected PDF tables into an editable workbook with diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport", browser: true),
        Route("pdf-pptx", "PDF", "PPTX", OfficeConversionInputKind.File, new[] { ".pdf" }, ".pptx", "OfficeIMO.Pdf.PowerPoint", "PdfDocument.Load(stream).SaveAsPowerPoint(output, options)", "Reconstruct supported PDF content as native slide objects, or select explicit visual, hybrid, and tables-only projections with diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport", browser: true),
        Route("pdf-html", "PDF", "HTML", OfficeConversionInputKind.File, new[] { ".pdf" }, ".html", "OfficeIMO.Html.Pdf", "PdfDocument.Load(stream).SaveAsHtml(output, options)", "Project PDF content into semantic or positioned-review HTML with explicit diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport", browser: true),
        Route("pdf-epub", "PDF", "EPUB", OfficeConversionInputKind.File, new[] { ".pdf" }, ".epub", "OfficeIMO.Workflows", "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, options)", "Build an EPUB that reflows recoverable PDF text and keeps unresolved pages as fixed-layout images, with optional OCR.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("pdf-markdown", "PDF", "Markdown", OfficeConversionInputKind.File, new[] { ".pdf" }, ".md", "OfficeIMO.Pdf", "PdfDocument.Load(stream).ExtractMarkdown(options)", "Reconstruct PDF logical content as Markdown with explicit fixed-layout loss diagnostics.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("pdf-png", "PDF", "PNG", OfficeConversionInputKind.File, new[] { ".pdf" }, ".png", "OfficeIMO.Pdf", "PdfDocument.Load(stream).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Png })", "Render PDF pages as individual image results with diagnostics; the browser packages multiple results as a ZIP.", OfficeConversionFidelityKind.FixedLayout, "IReadOnlyList<OfficeImageExportResult>", browser: true),
        Route("pdf-rtf", "PDF", "RTF", OfficeConversionInputKind.File, new[] { ".pdf" }, ".rtf", "OfficeIMO.Rtf.Pdf", "PdfDocument.Load(stream).ToRtf(options)", "Import PDF logical content into semantic RTF with diagnostics.", OfficeConversionFidelityKind.Editable, "RtfDocument"),
        Route("pdf-odt", "PDF", "ODT", OfficeConversionInputKind.File, new[] { ".pdf" }, ".odt", "OfficeIMO.OpenDocument.Odt.Pdf", "PdfDocument.Load(stream).SaveAsOdt(output, options)", "Import PDF logical content into OpenDocument Text with diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("pdf-ods", "PDF", "ODS", OfficeConversionInputKind.File, new[] { ".pdf" }, ".ods", "OfficeIMO.OpenDocument.Ods.Pdf", "PdfDocument.Load(stream).SaveAsOds(output, options)", "Import detected PDF tables into an OpenDocument spreadsheet with diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("pdf-odp", "PDF", "ODP", OfficeConversionInputKind.File, new[] { ".pdf" }, ".odp", "OfficeIMO.OpenDocument.Odp.Pdf", "PdfDocument.Load(stream).SaveAsOdp(output, options)", "Import PDF pages into an OpenDocument presentation profile with diagnostics.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("mhtml-pdf", "MHTML", "PDF", OfficeConversionInputKind.File, new[] { ".mhtml", ".mht" }, ".pdf", "OfficeIMO.Mhtml.Pdf", "MhtmlDocument.Load(stream, options).SaveAsPdf(output, pdfOptions)", "Render a bounded MHTML archive into a fixed-layout PDF.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("docx-google-docs", "DOCX", "Google Docs", OfficeConversionInputKind.File, new[] { ".docx" }, ".gdoc", "OfficeIMO.Word.GoogleDocs", "WordDocument.Load(stream).ExportToGoogleDocsAsync(session, options)", "Export editable Word content to an authenticated Google document.", OfficeConversionFidelityKind.Editable, "Task<GoogleDocumentReference>"),
        Route("google-docs-docx", "Google Docs", "DOCX", OfficeConversionInputKind.RemoteResource, new[] { ".gdoc" }, ".docx", "OfficeIMO.Word.GoogleDocs", "session.ImportGoogleDocAsync(documentId, options)", "Import an authenticated Google document through native projection or Drive DOCX conversion.", OfficeConversionFidelityKind.Editable, "Task<GoogleDocsImportResult>"),
        Route("xlsx-google-sheets", "XLSX", "Google Sheets", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".gsheet", "OfficeIMO.Excel.GoogleSheets", "ExcelDocument.Load(stream).ExportToGoogleSheetsAsync(session, options)", "Export an editable workbook to an authenticated Google spreadsheet.", OfficeConversionFidelityKind.Editable, "Task<GoogleSpreadsheetReference>"),
        Route("google-sheets-xlsx", "Google Sheets", "XLSX", OfficeConversionInputKind.RemoteResource, new[] { ".gsheet" }, ".xlsx", "OfficeIMO.Excel.GoogleSheets", "session.ImportGoogleSheetAsync(spreadsheetId, options)", "Import an authenticated Google spreadsheet through native projection or Drive XLSX conversion.", OfficeConversionFidelityKind.Editable, "Task<GoogleSheetsImportResult>"),
        Route("pptx-google-slides", "PPTX", "Google Slides", OfficeConversionInputKind.File, new[] { ".pptx" }, ".gslides", "OfficeIMO.PowerPoint.GoogleSlides", "PowerPointDocument.Load(stream).ExportToGoogleSlidesAsync(session, options)", "Export an editable presentation to an authenticated Google presentation.", OfficeConversionFidelityKind.Editable, "Task<GooglePresentationReference>"),
        Route("google-slides-pptx", "Google Slides", "PPTX", OfficeConversionInputKind.RemoteResource, new[] { ".gslides" }, ".pptx", "OfficeIMO.PowerPoint.GoogleSlides", "session.ImportGoogleSlidesAsync(presentationId, options)", "Import an authenticated Google presentation through native projection or Drive PPTX conversion.", OfficeConversionFidelityKind.Editable, "Task<GoogleSlidesImportResult>"),
        Route("adf-markdown", "ADF", "Markdown", OfficeConversionInputKind.Text, new[] { ".adf", ".json" }, ".md", "OfficeIMO.Adf", "AdfDocument.Parse(json).ToMarkdown(options)", "Project Atlassian Document Format JSON into portable Markdown with fidelity diagnostics.", OfficeConversionFidelityKind.Semantic, "MarkdownDocument"),
        Route("markdown-adf", "Markdown", "ADF", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".adf", "OfficeIMO.Adf", "MarkdownDocument.Parse(markdown).ToAdf(options)", "Convert typed Markdown into Atlassian Document Format JSON.", OfficeConversionFidelityKind.Semantic, "AdfDocument"),
        Route("adf-html", "ADF", "HTML", OfficeConversionInputKind.Text, new[] { ".adf", ".json" }, ".html", "OfficeIMO.Adf", "AdfDocument.Parse(json).ToHtml(options)", "Render Atlassian Document Format through the canonical Markdown and HTML models.", OfficeConversionFidelityKind.Semantic, "string"),
        Route("html-adf", "HTML", "ADF", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".adf", "OfficeIMO.Adf", "HtmlConversionDocument.Parse(html).ToAdf(options)", "Project bounded HTML through Markdown into Atlassian Document Format.", OfficeConversionFidelityKind.Semantic, "AdfDocument"),
        Route("markdown-confluence", "Markdown", "Confluence", OfficeConversionInputKind.Text, new[] { ".md", ".markdown", ".txt" }, ".adf", "OfficeIMO.Confluence", "MarkdownDocument.Parse(markdown).ToConfluence(options)", "Create a Confluence ADF or storage body from Markdown.", OfficeConversionFidelityKind.Semantic, "ConfluencePageBody"),
        Route("html-confluence", "HTML", "Confluence", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, ".adf", "OfficeIMO.Confluence", "HtmlConversionDocument.Parse(html).ToConfluence(options)", "Create a Confluence storage or ADF body from bounded HTML.", OfficeConversionFidelityKind.Semantic, "ConfluencePageBody"),
        Route("confluence-markdown", "Confluence", "Markdown", OfficeConversionInputKind.ObjectModel, new[] { ".adf", ".json" }, ".md", "OfficeIMO.Confluence", "page.ToMarkdown(options)", "Project a materialized Confluence page body to Markdown with fidelity diagnostics.", OfficeConversionFidelityKind.Semantic, "MarkdownDocument"),
        Route("confluence-html", "Confluence", "HTML", OfficeConversionInputKind.ObjectModel, new[] { ".adf", ".json" }, ".html", "OfficeIMO.Confluence", "page.ToHtml(options)", "Project a materialized Confluence page body to HTML with fidelity diagnostics.", OfficeConversionFidelityKind.Semantic, "string"),
        Route("mdb-accdb", "MDB", "ACCDB", OfficeConversionInputKind.File, new[] { ".mdb" }, ".accdb", "OfficeIMO.Access", "AccessDocument.Load(source).Save(destination)", "Convert a Jet 4 table database to ACE 12 without accepting omissions.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("accdb-mdb", "ACCDB", "MDB", OfficeConversionInputKind.File, new[] { ".accdb" }, ".mdb", "OfficeIMO.Access", "AccessDocument.Load(source).Save(destination)", "Convert an ACE 12 table database to Jet 4 without accepting omissions.", OfficeConversionFidelityKind.Editable, "OfficeConversionReport"),
        Route("csv-xlsx", "CSV", "XLSX", OfficeConversionInputKind.File, new[] { ".csv", ".tsv" }, ".xlsx", "OfficeIMO.Excel.Csv", "CsvDocument.Load(stream).ToExcel(options)", "Import delimited values into an editable workbook.", OfficeConversionFidelityKind.Editable, "ExcelDocument"),
        Route("xlsx-csv", "XLSX", "CSV", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".csv", "OfficeIMO.Excel.Csv", "ExcelDocument.Load(stream).Sheets[0].ToCsv(options)", "Export a worksheet used range as delimited values.", OfficeConversionFidelityKind.Semantic, "CsvDocument"),
        Route("json-jsonl", "JSON", "JSON Lines", OfficeConversionInputKind.File, new[] { ".json" }, ".jsonl", "OfficeIMO.Data.Conversions", "JsonNode.Parse(stream).SaveAsJson(output, new DataConversionOptions { JsonLines = true })", "Stream JSON data to JSON Lines with exact numbers and reported loss.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("json-xml", "JSON", "XML", OfficeConversionInputKind.File, new[] { ".json" }, ".xml", "OfficeIMO.Data.Conversions", "JsonNode.Parse(stream).SaveAsXml(output, options)", "Write JSON data as XML: one root element, @name attributes, #text and repeated elements for arrays.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("json-csv", "JSON", "CSV", OfficeConversionInputKind.File, new[] { ".json" }, ".csv", "OfficeIMO.Data.Conversions", "JsonNode.Parse(stream).SaveAsCsv(output, options)", "Write the rows of JSON data as CSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("json-xlsx", "JSON", "XLSX", OfficeConversionInputKind.File, new[] { ".json" }, ".xlsx", "OfficeIMO.Data.Conversions.Excel", "JsonNode.Parse(stream).SaveAsExcel(output, options)", "Write the rows of JSON data as XLSX: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-json", "JSON Lines", "JSON", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".json", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Stream JSON Lines data to JSON with exact numbers and reported loss.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-xml", "JSON Lines", "XML", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".xml", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write JSON Lines data as XML: one root element, @name attributes, #text and repeated elements for arrays.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-csv", "JSON Lines", "CSV", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".csv", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write the rows of JSON Lines data as CSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-xlsx", "JSON Lines", "XLSX", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".xlsx", "OfficeIMO.Data.Conversions.Excel", "OfficeConverter.Convert(inputPath, outputPath)", "Write the rows of JSON Lines data as XLSX: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-json", "YAML", "JSON", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".json", "OfficeIMO.Data.Conversions", "YamlDocument.Load(stream).SaveAsJson(output, options)", "Stream YAML data to JSON with exact numbers and reported loss.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-jsonl", "YAML", "JSON Lines", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".jsonl", "OfficeIMO.Data.Conversions", "YamlDocument.Load(stream).SaveAsJson(output, new DataConversionOptions { JsonLines = true })", "Stream YAML data to JSON Lines with exact numbers and reported loss.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-xml", "YAML", "XML", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".xml", "OfficeIMO.Data.Conversions", "YamlDocument.Load(stream).SaveAsXml(output, options)", "Write YAML data as XML: one root element, @name attributes, #text and repeated elements for arrays.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-csv", "YAML", "CSV", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".csv", "OfficeIMO.Data.Conversions", "YamlDocument.Load(stream).SaveAsCsv(output, options)", "Write the rows of YAML data as CSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-xlsx", "YAML", "XLSX", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".xlsx", "OfficeIMO.Data.Conversions.Excel", "YamlDocument.Load(stream).SaveAsExcel(output, options)", "Write the rows of YAML data as XLSX: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-json", "XML", "JSON", OfficeConversionInputKind.File, new[] { ".xml" }, ".json", "OfficeIMO.Data.Conversions", "XDocument.Load(stream).SaveAsJson(output, options)", "Read XML as JSON data: the root element is the top-level key, attributes are @name, repeated elements are arrays.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-jsonl", "XML", "JSON Lines", OfficeConversionInputKind.File, new[] { ".xml" }, ".jsonl", "OfficeIMO.Data.Conversions", "XDocument.Load(stream).SaveAsJson(output, new DataConversionOptions { JsonLines = true })", "Read XML as JSON Lines data: the root element is the top-level key, attributes are @name, repeated elements are arrays.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-csv", "XML", "CSV", OfficeConversionInputKind.File, new[] { ".xml" }, ".csv", "OfficeIMO.Data.Conversions", "XDocument.Load(stream).SaveAsCsv(output, options)", "Write the rows of XML data as CSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-xlsx", "XML", "XLSX", OfficeConversionInputKind.File, new[] { ".xml" }, ".xlsx", "OfficeIMO.Data.Conversions.Excel", "XDocument.Load(stream).SaveAsExcel(output, options)", "Write the rows of XML data as XLSX: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("csv-json", "CSV", "JSON", OfficeConversionInputKind.File, new[] { ".csv" }, ".json", "OfficeIMO.Data.Conversions", "CsvDocument.Load(stream).SaveAsJson(output, options)", "Write CSV rows as JSON objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("csv-jsonl", "CSV", "JSON Lines", OfficeConversionInputKind.File, new[] { ".csv" }, ".jsonl", "OfficeIMO.Data.Conversions", "CsvDocument.Load(stream).SaveAsJson(output, new DataConversionOptions { JsonLines = true })", "Write CSV rows as JSON Lines objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("csv-xml", "CSV", "XML", OfficeConversionInputKind.File, new[] { ".csv" }, ".xml", "OfficeIMO.Data.Conversions", "CsvDocument.Load(stream).SaveAsXml(output, options)", "Write CSV rows as XML objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xlsx-json", "XLSX", "JSON", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".json", "OfficeIMO.Data.Conversions.Excel", "ExcelDocument.Load(stream).SaveAsJson(output, options)", "Write XLSX rows as JSON objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xlsx-jsonl", "XLSX", "JSON Lines", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".jsonl", "OfficeIMO.Data.Conversions.Excel", "ExcelDocument.Load(stream).SaveAsJson(output, new DataConversionOptions { JsonLines = true })", "Write XLSX rows as JSON Lines objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xlsx-xml", "XLSX", "XML", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".xml", "OfficeIMO.Data.Conversions.Excel", "ExcelDocument.Load(stream).SaveAsXml(output, options)", "Write XLSX rows as XML objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("json-yaml", "JSON", "YAML", OfficeConversionInputKind.File, new[] { ".json" }, ".yaml", "OfficeIMO.Data.Conversions", "JsonNode.Parse(stream).SaveAsYaml(output, options)", "Write JSON data as YAML, quoting strings that YAML 1.1 readers could take for another type.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-yaml", "JSON Lines", "YAML", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".yaml", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write each JSON Lines record as one document of a YAML stream.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-yaml", "XML", "YAML", OfficeConversionInputKind.File, new[] { ".xml" }, ".yaml", "OfficeIMO.Data.Conversions", "XDocument.Load(stream).SaveAsYaml(output, options)", "Write XML as YAML data with the documented XML convention, keeping comments.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("csv-yaml", "CSV", "YAML", OfficeConversionInputKind.File, new[] { ".csv" }, ".yaml", "OfficeIMO.Data.Conversions", "CsvDocument.Load(stream).SaveAsYaml(output, options)", "Write CSV rows as a YAML sequence of mappings: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xlsx-yaml", "XLSX", "YAML", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".yaml", "OfficeIMO.Data.Conversions.Excel", "ExcelDocument.Load(stream).SaveAsYaml(output, options)", "Write worksheet rows as YAML: one sequence per sheet, keyed by sheet name when there are several.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-json", "TOML", "JSON", OfficeConversionInputKind.File, new[] { ".toml" }, ".json", "OfficeIMO.Data.Conversions", "TomlDocument.Load(stream).SaveAsJson(output, options)", "Write TOML as JSON data: tables are objects, arrays of tables are arrays and date-times become RFC 3339 strings.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-jsonl", "TOML", "JSON Lines", OfficeConversionInputKind.File, new[] { ".toml" }, ".jsonl", "OfficeIMO.Data.Conversions", "TomlDocument.Load(stream).SaveAsJson(output, new DataConversionOptions { JsonLines = true })", "Write TOML as JSON Lines data: tables are objects, arrays of tables are arrays and date-times become RFC 3339 strings.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-yaml", "TOML", "YAML", OfficeConversionInputKind.File, new[] { ".toml" }, ".yaml", "OfficeIMO.Data.Conversions", "TomlDocument.Load(stream).SaveAsYaml(output, options)", "Write TOML as YAML data, keeping comments and quoting strings that YAML 1.1 readers could take for another type.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-xml", "TOML", "XML", OfficeConversionInputKind.File, new[] { ".toml" }, ".xml", "OfficeIMO.Data.Conversions", "TomlDocument.Load(stream).SaveAsXml(output, options)", "Write TOML as XML: one root element, repeated elements for arrays and comments kept.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-csv", "TOML", "CSV", OfficeConversionInputKind.File, new[] { ".toml" }, ".csv", "OfficeIMO.Data.Conversions", "TomlDocument.Load(stream).SaveAsCsv(output, options)", "Write the rows of TOML data, such as an array of tables chosen with Select, as CSV with path columns.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-tsv", "TOML", "TSV", OfficeConversionInputKind.File, new[] { ".toml" }, ".tsv", "OfficeIMO.Data.Conversions", "TomlDocument.Load(stream).SaveAsCsv(tsvPath, options)", "Write the rows of TOML data, such as an array of tables chosen with Select, as TSV with path columns.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("toml-xlsx", "TOML", "XLSX", OfficeConversionInputKind.File, new[] { ".toml" }, ".xlsx", "OfficeIMO.Data.Conversions.Excel", "TomlDocument.Load(stream).SaveAsExcel(output, options)", "Write the rows of TOML data, such as an array of tables chosen with Select, as XLSX with path columns.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("json-toml", "JSON", "TOML", OfficeConversionInputKind.File, new[] { ".json" }, ".toml", "OfficeIMO.Data.Conversions", "JsonNode.Parse(stream).SaveAsToml(output, options)", "Write JSON data as TOML: objects become tables and arrays of objects become arrays of tables; nulls are omitted and reported.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-toml", "JSON Lines", "TOML", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".toml", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write JSON Lines records as an array of tables named by RootName.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-toml", "YAML", "TOML", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".toml", "OfficeIMO.Data.Conversions", "YamlDocument.Load(stream).SaveAsToml(output, options)", "Write YAML data as TOML, keeping comments; nulls are omitted and reported.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-toml", "XML", "TOML", OfficeConversionInputKind.File, new[] { ".xml" }, ".toml", "OfficeIMO.Data.Conversions", "XDocument.Load(stream).SaveAsToml(output, options)", "Write XML as TOML data with the documented XML convention, keeping comments.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("csv-toml", "CSV", "TOML", OfficeConversionInputKind.File, new[] { ".csv" }, ".toml", "OfficeIMO.Data.Conversions", "CsvDocument.Load(stream).SaveAsToml(output, options)", "Write CSV rows as an array of tables: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("tsv-toml", "TSV", "TOML", OfficeConversionInputKind.File, new[] { ".tsv", ".tab" }, ".toml", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write TSV rows as an array of tables: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xlsx-toml", "XLSX", "TOML", OfficeConversionInputKind.File, new[] { ".xlsx" }, ".toml", "OfficeIMO.Data.Conversions.Excel", "ExcelDocument.Load(stream).SaveAsToml(output, options)", "Write worksheet rows as TOML: an array of tables per sheet.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("tsv-json", "TSV", "JSON", OfficeConversionInputKind.File, new[] { ".tsv", ".tab" }, ".json", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write TSV rows as JSON objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("tsv-jsonl", "TSV", "JSON Lines", OfficeConversionInputKind.File, new[] { ".tsv", ".tab" }, ".jsonl", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write TSV rows as JSON Lines objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("tsv-yaml", "TSV", "YAML", OfficeConversionInputKind.File, new[] { ".tsv", ".tab" }, ".yaml", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write TSV rows as a YAML sequence of mappings: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("tsv-xml", "TSV", "XML", OfficeConversionInputKind.File, new[] { ".tsv", ".tab" }, ".xml", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write TSV rows as XML objects: path headers rebuild nested values and untyped text is inferred per column.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("json-tsv", "JSON", "TSV", OfficeConversionInputKind.File, new[] { ".json" }, ".tsv", "OfficeIMO.Data.Conversions", "JsonNode.Parse(stream).SaveAsCsv(tsvPath, options)", "Write the rows of JSON data as TSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("jsonl-tsv", "JSON Lines", "TSV", OfficeConversionInputKind.File, new[] { ".jsonl", ".ndjson" }, ".tsv", "OfficeIMO.Data.Conversions", "OfficeConverter.Convert(inputPath, outputPath)", "Write the rows of JSON Lines data as TSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("yaml-tsv", "YAML", "TSV", OfficeConversionInputKind.File, new[] { ".yaml", ".yml" }, ".tsv", "OfficeIMO.Data.Conversions", "YamlDocument.Load(stream).SaveAsCsv(tsvPath, options)", "Write the rows of YAML data as TSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("xml-tsv", "XML", "TSV", OfficeConversionInputKind.File, new[] { ".xml" }, ".tsv", "OfficeIMO.Data.Conversions", "XDocument.Load(stream).SaveAsCsv(tsvPath, options)", "Write the rows of XML data as TSV: nested values become path columns such as address.city and tags[0].", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("dbf-csv", "DBF/xBase", "CSV", OfficeConversionInputKind.File, new[] { ".dbf" }, ".csv", "OfficeIMO.Csv", "DbfDataReader.Open(path), then new CsvRowWriter(writer, options).WriteDataReader(reader)", "Export typed DBF rows and supported memos through DBAClientX.Dbf; binary values become Base64.", OfficeConversionFidelityKind.Semantic, "void"),
        Route("dbf-xlsx", "DBF/xBase", "XLSX", OfficeConversionInputKind.File, new[] { ".dbf" }, ".xlsx", "OfficeIMO.Excel", "DbfDataReader.Open(path), then ExcelDocument.CreateWriter(stream, options).WriteTable(name, reader)", "Create a workbook from typed DBF rows and supported memos through DBAClientX.Dbf.", OfficeConversionFidelityKind.Editable, "ExcelDataSetImportResult"),
        Route("officemarkup-docx", "OfficeIMO Markup", "DOCX", OfficeConversionInputKind.Text, new[] { ".omd", ".office.md" }, ".docx", "OfficeIMO.Markup.Word", "OfficeMarkupParser.Parse(markup, options).Document.ToWord(exportOptions)", "Render document-profile OfficeIMO Markup into an editable Word document.", OfficeConversionFidelityKind.Editable, "WordDocument"),
        Route("officemarkup-xlsx", "OfficeIMO Markup", "XLSX", OfficeConversionInputKind.Text, new[] { ".omd", ".office.md" }, ".xlsx", "OfficeIMO.Markup.Excel", "OfficeMarkupParser.Parse(markup, options).Document.ToExcel(exportOptions)", "Render workbook-profile OfficeIMO Markup into an editable Excel workbook.", OfficeConversionFidelityKind.Editable, "ExcelDocument"),
        Route("officemarkup-pptx", "OfficeIMO Markup", "PPTX", OfficeConversionInputKind.Text, new[] { ".omd", ".office.md" }, ".pptx", "OfficeIMO.Markup.PowerPoint", "OfficeMarkupParser.Parse(markup, options).Document.ToPowerPoint(exportOptions)", "Render presentation-profile OfficeIMO Markup into an editable PowerPoint presentation.", OfficeConversionFidelityKind.Editable, "PowerPointDocument"),
        Route("visio-binary-vsdx", "Binary Visio", "VSDX", OfficeConversionInputKind.File, new[] { ".vsd" }, ".vsdx", "OfficeIMO.Visio", "VisioDocument.Load(stream, new VisioLoadOptions { OnReport = importReports.Add }).Save(output)", "Reconstruct the version 11 cached shape model as an editable drawing with an import report.", OfficeConversionFidelityKind.Editable, "VisioDocument"),
        Route("visio-binary-vssx", "Binary Visio stencil", "VSSX", OfficeConversionInputKind.File, new[] { ".vss" }, ".vssx", "OfficeIMO.Visio", "VisioDocument.Load(stream, new VisioLoadOptions { PackageType = VisioPackageType.Stencil, OnReport = importReports.Add }).Save(output)", "Reconstruct supported cached masters as a modern stencil with an import report.", OfficeConversionFidelityKind.Editable, "VisioDocument"),
        Route("visio-binary-vstx", "Binary Visio template", "VSTX", OfficeConversionInputKind.File, new[] { ".vst" }, ".vstx", "OfficeIMO.Visio", "VisioDocument.Load(stream, new VisioLoadOptions { PackageType = VisioPackageType.Template, OnReport = importReports.Add }).Save(output)", "Reconstruct supported cached pages and masters as a modern template with an import report.", OfficeConversionFidelityKind.Editable, "VisioDocument"),
        Route("visio-binary-svg", "Binary Visio", "SVG", OfficeConversionInputKind.File, new[] { ".vsd", ".vst" }, ".svg", "OfficeIMO.Visio", "var svg = VisioDocument.Load(sourcePath, new VisioLoadOptions { OnReport = importReports.Add }).ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg })", "Infer the drawing or template family from the source path and render a selected page; retain the source import report alongside the SVG.", OfficeConversionFidelityKind.FixedLayout, "OfficeImageExportResult"),
        Route("visio-binary-pdf", "Binary Visio", "PDF", OfficeConversionInputKind.File, new[] { ".vsd", ".vst" }, ".pdf", "OfficeIMO.Visio.Pdf", "var saved = VisioDocument.Load(sourcePath, new VisioLoadOptions { OnReport = importReports.Add }).SaveAsPdf(output, new VisioPdfExportOptions { Mode = VisioPdfProjectionMode.DiagramPages })", "Infer the drawing or template family from the source path and project pages through the existing PDF engine; retain source import and projection diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("visio-pdf", "Visio", "PDF", OfficeConversionInputKind.File, new[] { ".vsdx", ".vdx", ".vtx" }, ".pdf", "OfficeIMO.Visio.Pdf", "VisioDocument.Load(stream).SaveAsPdf(output, options)", "Export cached diagram pages or a semantic text and topology report, with explicit source and PDF loss diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("odg-pdf", "ODG/FODG", "PDF", OfficeConversionInputKind.File, new[] { ".odg", ".fodg" }, ".pdf", "OfficeIMO.OpenDocument.Odg.Pdf", "OdgDocument.Load(stream).SaveAsPdf(output, options)", "Render Draw pages at their source dimensions with page-qualified projection losses.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("project-xml", "Project", "Project XML", OfficeConversionInputKind.File, new[] { ".mpp", ".mpt", ".mpx" }, ".xml", "OfficeIMO.Workflows", "ProjectDocument.Load(stream).Save(output, options)", "Export the stored schedule to Project XML with field and preservation diagnostics.", OfficeConversionFidelityKind.Semantic, "void"),
        Route("project-xml-mpp", "Project XML", "Project", OfficeConversionInputKind.File, new[] { ".xml" }, ".mpp", "OfficeIMO.Workflows", "ProjectDocument.Load(stream).Save(output, options)", "Create a schedule from representable Project XML. MPP14 is the default. Reject any fidelity loss.", OfficeConversionFidelityKind.Semantic, "void"),
        Route("project-pdf", "Project", "PDF", OfficeConversionInputKind.File, new[] { ".mpp", ".mpt", ".mpx" }, ".pdf", "OfficeIMO.Project.Pdf", "ProjectDocument.Load(stream).CreateView().SaveAsPdf(output, options)", "Render stored task dates as a portable Gantt report.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport"),
        Route("project-html", "Project", "HTML", OfficeConversionInputKind.File, new[] { ".mpp", ".mpt", ".mpx" }, ".html", "OfficeIMO.Workflows", "ProjectDocument.Load(stream).CreateView().SaveAsHtml(output, options)", "Export stored task dates as an HTML table and Gantt report.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("project-docx", "Project", "DOCX", OfficeConversionInputKind.File, new[] { ".mpp", ".mpt", ".mpx" }, ".docx", "OfficeIMO.Workflows", "ProjectDocument.Load(stream).CreateView().SaveAsWord(output, options)", "Create a Word report of stored tasks and dates with a Gantt chart.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("project-pptx", "Project", "PPTX", OfficeConversionInputKind.File, new[] { ".mpp", ".mpt", ".mpx" }, ".pptx", "OfficeIMO.Workflows", "ProjectDocument.Load(stream).CreateView().SaveAsPowerPoint(output, options)", "Present stored tasks and dates with a Gantt chart.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("project-xlsx", "Project", "XLSX", OfficeConversionInputKind.File, new[] { ".mpp", ".mpt", ".mpx" }, ".xlsx", "OfficeIMO.Workflows", "ProjectDocument.Load(stream).ExportTables().SaveAsExcel(output, options)", "Report stored tasks, resources, assignments and calendars in four worksheets with transfer notes.", OfficeConversionFidelityKind.Semantic, "OfficeConversionReport"),
        Route("publisher-pdf", "Publisher", "PDF", OfficeConversionInputKind.File, new[] { ".pub" }, ".pdf", "OfficeIMO.Publisher.Pdf", "PublisherDocument.Load(stream, readOptions).SaveAsPdf(output, pdfOptions)", "Recover native publication pages with searchable text and carry source and PDF fidelity diagnostics.", OfficeConversionFidelityKind.FixedLayout, "OfficeConversionReport", browser: true)
        };

        AddNativeOfficeRoutes(routes);
        AddEmailRoutes(routes);
        AddBibliographyRoutes(routes);
        AddIWorkRoutes(routes);
        AddReportRoutes(routes);
        AddImageRoutes(routes, "docx", "DOCX", OfficeConversionInputKind.File, new[] { ".docx" }, "OfficeIMO.Word.Pdf", "WordDocument.Load(stream).ToImages(new WordImageExportOptions { Format = format })");
        AddImageRoutes(routes, "xlsx", "XLSX", OfficeConversionInputKind.File, new[] { ".xlsx" }, "OfficeIMO.Excel", "ExcelDocument.Load(stream).ToImages(new ExcelImageExportOptions { Format = format })");
        AddImageRoutes(routes, "pptx", "PPTX", OfficeConversionInputKind.File, new[] { ".pptx" }, "OfficeIMO.PowerPoint", "PowerPointDocument.Load(stream).ToImages(new PowerPointImageExportOptions { Format = format })");
        AddImageRoutes(routes, "html", "HTML", OfficeConversionInputKind.Text, new[] { ".html", ".htm", ".txt" }, "OfficeIMO.Html.Pdf", "HtmlConversionDocument.Parse(html).ToImages(new HtmlRenderOptions { Format = format })");
        AddImageRoutes(routes, "onenote", "OneNote", OfficeConversionInputKind.File, new[] { ".one" }, "OfficeIMO.OneNote", "OneNoteSection.Load(stream).ToImages(new OneNoteImageExportOptions { Format = format })");
        AddImageRoutes(routes, "visio", "Visio", OfficeConversionInputKind.File, new[] { ".vsdx" }, "OfficeIMO.Visio", "VisioDocument.Load(stream).ToImages(new VisioImageExportOptions { Format = format })");
        AddImageRoutes(routes, "email", "Email", OfficeConversionInputKind.File, new[] { ".eml" }, "OfficeIMO.Email.Pdf", "EmailDocument.Load(stream).ToImages(new EmailImageExportOptions { Format = format })");
        AddImageRoutes(routes, "epub", "EPUB", OfficeConversionInputKind.File, new[] { ".epub" }, "OfficeIMO.Epub.Image", "EpubDocument.Load(stream, readOptions).ToImages(new EpubImageExportOptions { Format = format })");
        AddImageRoutes(routes, "odt", "ODT", OfficeConversionInputKind.File, new[] { ".odt" }, "OfficeIMO.OpenDocument.Odt.Pdf", "OdtDocument.Load(stream).ToImages(new OdtImageExportOptions { Format = format })");
        AddImageRoutes(routes, "ods", "ODS", OfficeConversionInputKind.File, new[] { ".ods" }, "OfficeIMO.Excel.OpenDocument", "OdsDocument.Load(stream).ToImages(new OdsImageExportOptions { Format = format })");
        AddImageRoutes(routes, "odp", "ODP", OfficeConversionInputKind.File, new[] { ".odp" }, "OfficeIMO.PowerPoint.OpenDocument", "OdpDocument.Load(stream).ToImages(new OdpImageExportOptions { Format = format })");
        AddImageRoutes(routes, "rtf", "RTF", OfficeConversionInputKind.File, new[] { ".rtf" }, "OfficeIMO.Rtf.Pdf", "RtfDocument.Load(stream).ToImages(new RtfImageExportOptions { Format = format })");
        AddImageRoutes(routes, "mhtml", "MHTML", OfficeConversionInputKind.File, new[] { ".mhtml", ".mht" }, "OfficeIMO.Mhtml.Pdf", "MhtmlDocument.Load(stream).ToImages(new MhtmlImageExportOptions { Format = format })");
        AddImageRoutes(routes, "odg", "ODG/FODG", OfficeConversionInputKind.File, new[] { ".odg" }, "OfficeIMO.OpenDocument", "OdgDocument.Load(stream).ToImages(new OfficeImageExportOptions { Format = format })");
        AddImageRoutes(routes, "xps", "XPS/OpenXPS", OfficeConversionInputKind.File, new[] { ".xps", ".oxps" }, "OfficeIMO.Xps", "XpsDocument.Load(stream).ToImages(new OfficeImageExportOptions { Format = format })");
        AddImageRoutes(routes, "publisher", "Publisher", OfficeConversionInputKind.File, new[] { ".pub" }, "OfficeIMO.Publisher", "PublisherDocument.Load(stream).ToImages(new PublisherImageExportOptions { Format = format })");
        AddImageRoutes(routes, "djvu", "DjVu", OfficeConversionInputKind.File, new[] { ".djvu", ".djv" }, "OfficeIMO.DjVu", "DjVuDocument.Load(stream).ToImages(new DjVuImageExportOptions { Format = format })");
        AddImageRoutes(routes, "project", "Project", OfficeConversionInputKind.ObjectModel, new[] { ".mpp", ".mpt", ".xml" }, "OfficeIMO.Workflows", "project.CreateView(viewOptions, schedule).ToImages(new ProjectImageExportOptions { Format = format })");
        AddImageRoutes(routes, "pdf", "PDF", OfficeConversionInputKind.File, new[] { ".pdf" }, "OfficeIMO.Pdf", "PdfDocument.Load(stream).ToImages(new PdfImageExportOptions { Format = format })", "IReadOnlyList<OfficeImageExportResult>");
        return routes.ToArray();
    }

    private static void AddEmailRoutes(ICollection<OfficeConversionCapability> routes) {
        var formats = new[] {
            (Id: "eml", Label: "EML", Extensions: new[] { ".eml", ".mime" }, Extension: ".eml", EnumValue: "Eml"),
            (Id: "msg", Label: "MSG", Extensions: new[] { ".msg" }, Extension: ".msg", EnumValue: "OutlookMsg"),
            (Id: "oft", Label: "OFT", Extensions: new[] { ".oft" }, Extension: ".oft", EnumValue: "OutlookTemplate"),
            (Id: "tnef", Label: "TNEF", Extensions: new[] { ".tnef", ".dat" }, Extension: ".tnef", EnumValue: "Tnef")
        };
        foreach (var source in formats) {
            foreach (var target in formats) {
                if (source.Id == target.Id) continue;
                routes.Add(Route(
                    "email-" + source.Id + "-" + target.Id,
                    source.Label,
                    target.Label,
                    OfficeConversionInputKind.File,
                    source.Extensions,
                    target.Extension,
                    "OfficeIMO.Email",
                    "EmailDocument.Load(path).Save(outputPath, new EmailSaveOptions { Format = EmailFileFormat." + target.EnumValue + " })",
                    "Convert " + source.Label + " message content to " + target.Label + " with explicit loss analysis and write evidence.",
                    OfficeConversionFidelityKind.Editable,
                    "EmailSaveReport"));
            }
        }
    }

    private static void AddBibliographyRoutes(ICollection<OfficeConversionCapability> routes) {
        var formats = new[] {
            (Id: "bibtex", Label: "BibTeX", Extensions: new[] { ".bib" }, Extension: ".bib", EnumValue: "BibTex"),
            (Id: "biblatex", Label: "BibLaTeX", Extensions: new[] { ".bib" }, Extension: ".bib", EnumValue: "BibLatex"),
            (Id: "csl-json", Label: "CSL JSON", Extensions: new[] { ".json" }, Extension: ".json", EnumValue: "CslJson"),
            (Id: "ris", Label: "RIS", Extensions: new[] { ".ris" }, Extension: ".ris", EnumValue: "Ris"),
            (Id: "nbib", Label: "NBIB/MEDLINE", Extensions: new[] { ".nbib", ".medline" }, Extension: ".nbib", EnumValue: "Nbib"),
            (Id: "endnote-xml", Label: "EndNote XML", Extensions: new[] { ".xml" }, Extension: ".xml", EnumValue: "EndNoteXml")
        };
        foreach (var source in formats) {
            foreach (var target in formats) {
                if (source.Id == target.Id) continue;
                routes.Add(Route(
                    "bibliography-" + source.Id + "-" + target.Id,
                    source.Label,
                    target.Label,
                    OfficeConversionInputKind.File,
                    source.Extensions,
                    target.Extension,
                    "OfficeIMO.Bibliography",
                    "BibliographyDocument.Load(path, new BibliographyLoadOptions { Format = BibliographyFormat." + source.EnumValue + " }).Save(outputPath, new BibliographySaveOptions { Format = BibliographyFormat." + target.EnumValue + " })",
                    "Convert " + source.Label + " citation data to " + target.Label + " with a deterministic fidelity report.",
                    OfficeConversionFidelityKind.Editable,
                    "BibliographyConversionReport"));
            }
        }
    }

    private static void AddIWorkRoutes(ICollection<OfficeConversionCapability> routes) {
        routes.Add(Route(
            "pages-docx", "Pages", "DOCX", OfficeConversionInputKind.File, new[] { ".pages" }, ".docx",
            "OfficeIMO.Word.IWork", "IWorkDocument.Load(path, readOptions).SaveAsWord(output, options)",
            "Reconstruct a bounded Pages source as an editable Word document with source and fallback evidence.",
            OfficeConversionFidelityKind.Editable, "OfficeConversionReport"));
        routes.Add(Route(
            "numbers-xlsx", "Numbers", "XLSX", OfficeConversionInputKind.File, new[] { ".numbers" }, ".xlsx",
            "OfficeIMO.Excel.IWork", "IWorkDocument.Load(path, readOptions).SaveAsExcel(output, options)",
            "Reconstruct a bounded Numbers source as an editable Excel workbook with source and fallback evidence.",
            OfficeConversionFidelityKind.Editable, "OfficeConversionReport"));
        routes.Add(Route(
            "keynote-pptx", "Keynote", "PPTX", OfficeConversionInputKind.File, new[] { ".key" }, ".pptx",
            "OfficeIMO.PowerPoint.IWork", "IWorkDocument.Load(path, readOptions).SaveAsPowerPoint(output, options)",
            "Reconstruct a bounded Keynote source as an editable PowerPoint presentation with source and fallback evidence.",
            OfficeConversionFidelityKind.Editable, "OfficeConversionReport"));
        AddPdf("pages-pdf", "Pages", ".pages");
        AddPdf("numbers-pdf", "Numbers", ".numbers");
        AddPdf("keynote-pdf", "Keynote", ".key");

        void AddPdf(string id, string source, string extension) => routes.Add(Route(
            id, source, "PDF", OfficeConversionInputKind.File, new[] { extension }, ".pdf",
            "OfficeIMO.Workflows.IWork", "IWorkWorkflow.CreateRunner().RunAsync(request)",
            "Create a PDF when all supported source content can be reconstructed. Review reported font, layout, and rendering approximations.",
            OfficeConversionFidelityKind.FixedLayout, "OfficeWorkflowResult"));
    }

    private static void AddReportRoutes(ICollection<OfficeConversionCapability> routes) {
        foreach (var (target, label, fidelity, formatting, contract) in new[] {
            ("pdf", "PDF", OfficeConversionFidelityKind.FixedLayout, OfficeConversionTextFormattingKind.FixedLayoutAppearance,
                "Places the report's fonts, sizes, colors and emphasis on fixed PDF pages. Layout differences are listed in the report."),
            ("xlsx", "XLSX", OfficeConversionFidelityKind.Semantic, OfficeConversionTextFormattingKind.GeneratedReport,
                "The Data layout writes typed rows as worksheet tables. The Pages layout places report text in cells with its font, size and emphasis."),
            ("docx", "DOCX", OfficeConversionFidelityKind.Semantic, OfficeConversionTextFormattingKind.SemanticEquivalent,
                "Writes report text as editable paragraphs and tables with its font, size, color and emphasis. Page positions become document flow."),
            ("html", "HTML", OfficeConversionFidelityKind.FixedLayout, OfficeConversionTextFormattingKind.SemanticEquivalent,
                "The Pages layout keeps page size and positions and lets the browser draw the text. The Responsive layout writes document flow with the report's text styling."),
            ("rtf", "RTF", OfficeConversionFidelityKind.Semantic, OfficeConversionTextFormattingKind.SemanticEquivalent,
                "Writes report text as editable paragraphs and tables with its font, size, color and emphasis. Page positions become document flow."),
            ("csv", "CSV", OfficeConversionFidelityKind.Semantic, OfficeConversionTextFormattingKind.DataOnly,
                "Writes the rows of one dataset. CSV has no font or layout model."),
            ("json", "JSON", OfficeConversionFidelityKind.Semantic, OfficeConversionTextFormattingKind.DataOnly,
                "Writes the report's rows and parameter values. JSON has no font or layout model."),
            ("xml", "XML", OfficeConversionFidelityKind.Semantic, OfficeConversionTextFormattingKind.DataOnly,
                "Writes the report's rows and parameter values. XML has no font or layout model.")
        }) {
            routes.Add(new OfficeConversionCapability(
                "report-" + target, "Report definition", label, OfficeConversionInputKind.File,
                new[] { ".rpt", ".rdl", ".rdlc" }, "." + target, "OfficeIMO.Workflows",
                "OfficeWorkflow.RegisterConversions(); OfficeConverter.Convert(source, destination, new OfficeConversionOptions { RouteOptions = new OfficeReportExportOptions { DataPath = rows } })",
                "Export a local Crystal Reports, RDL or RDLC file with supplied or saved rows. No query runs and no server is contacted.",
                fidelity, "OfficeConversionReport",
                browserAvailable: false, agentDiscoverable: false,
                supportLevel: OfficeConversionSupportLevel.Targeted,
                supportEvidence: "OfficeIMO.Reporting.Tests cover Crystal and RDL definitions, data binding, parameters and every output; Workflows and host tests convert through the registered route.",
                knownLimitations: "Rows come from a JSON file, caller objects or the rows saved in a Crystal report. Queries, data sources and subreport connections are not run. Encrypted Crystal reports need the caller's format key. See OfficeIMO.Reporting/SUPPORT.md.",
                textFormatting: formatting, textFormattingContract: contract));
        }
    }

    private static void AddImageRoutes(
        ICollection<OfficeConversionCapability> routes,
        string idPrefix,
        string source,
        OfficeConversionInputKind inputKind,
        IEnumerable<string> sourceExtensions,
        string packageId,
        string api,
        string resultType = "IReadOnlyList<OfficeImageExportResult>") {
        var formats = new[] {
            (Id: "png", Label: "PNG", Extension: ".png"),
            (Id: "svg", Label: "SVG", Extension: ".svg"),
            (Id: "jpeg", Label: "JPEG", Extension: ".jpg"),
            (Id: "tiff", Label: "TIFF", Extension: ".tiff"),
            (Id: "webp", Label: "WebP", Extension: ".webp")
        };
        foreach (var format in formats) {
            string id = idPrefix + "-" + format.Id;
            if (routes.Any(route => string.Equals(route.Id, id, StringComparison.OrdinalIgnoreCase))) continue;
            routes.Add(Route(
                id,
                source,
                format.Label,
                inputKind,
                sourceExtensions,
                format.Extension,
                packageId,
                api,
                "Render " + source + " content as " + format.Label + " images through the shared image-export contract.",
                OfficeConversionFidelityKind.FixedLayout,
                resultType));
        }
    }

    private static OfficeConversionCapability Route(
        string id, string source, string target, OfficeConversionInputKind inputKind,
        IEnumerable<string> sourceExtensions, string targetExtension, string packageId,
        string api, string description, OfficeConversionFidelityKind fidelity,
        string resultContract, bool browser = false, bool expandModernOfficeFamily = true) =>
        CreateRoute(id, source, target, inputKind,
            expandModernOfficeFamily ? ExpandModernOfficeFamily(source, sourceExtensions) : sourceExtensions,
            targetExtension, packageId, api, description, fidelity, resultContract, browser);

    private static OfficeConversionCapability CreateRoute(
        string id, string source, string target, OfficeConversionInputKind inputKind,
        IEnumerable<string> sourceExtensions, string targetExtension, string packageId,
        string api, string description, OfficeConversionFidelityKind fidelity,
        string resultContract, bool browser) {
        OfficeConversionSupportAssessment support = OfficeConversionSupportAssessments.Get(id);
        (OfficeConversionTextFormattingKind textFormatting, string textFormattingContract) = GetTextFormattingContract(source, target);
        return new OfficeConversionCapability(
            id, source, target, inputKind, sourceExtensions, targetExtension,
            packageId, api, description, fidelity, resultContract, browser,
            agentDiscoverable: true,
            supportLevel: support.Level,
            supportEvidence: support.Evidence,
            knownLimitations: support.KnownLimitations,
            textFormatting: textFormatting,
            textFormattingContract: textFormattingContract);
    }

    private static IEnumerable<string> ExpandModernOfficeFamily(
        string source,
        IEnumerable<string> sourceExtensions) {
        string[]? family = source switch {
            "DOCX" => new[] { ".docx", ".docm", ".dotx", ".dotm" },
            "XLSX" => new[] { ".xlsx", ".xlsm", ".xltx", ".xltm", ".xlam" },
            "PPTX" => new[] { ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppam" },
            _ => null
        };
        return family == null
            ? sourceExtensions
            : family.Concat(sourceExtensions).Distinct(StringComparer.OrdinalIgnoreCase);
    }

    private static (OfficeConversionTextFormattingKind Kind, string Contract) GetTextFormattingContract(
        string source,
        string target) {
        if (source == "Project" && target == "PDF")
            return (OfficeConversionTextFormattingKind.FixedLayoutAppearance,
                "Renders stored schedule values with fixed Gantt report typography. Project views and source fonts are omitted.");
        if (source == "Project" && target is "PPTX" or "DOCX" or "HTML" or "XLSX") {
            return (OfficeConversionTextFormattingKind.GeneratedReport,
                "Uses report or table typography for stored schedule values. Project views, fonts and text styling are omitted.");
        }
        if (target == "AZW3") {
            return (OfficeConversionTextFormattingKind.SyntaxSubset,
                "Preserves semantic chapter markup, supported reflowable styles, and embedded TrueType and OpenType fonts.");
        }
        if (source == "Plain text" && target == "EPUB") {
            return (OfficeConversionTextFormattingKind.DataOnly,
                "Plain text supplies characters and line breaks. Paragraphs and chapter headings are inferred, and the EPUB applies its default typography.");
        }
        if (source == "EPUB" && target is "HTML" or "DOCX") {
            return (OfficeConversionTextFormattingKind.SyntaxSubset,
                "Retains supported heading styles and inline emphasis, decoration and script. Publication CSS, fonts and fixed-page layout are omitted with diagnostics.");
        }
        if (source is "Comic book ZIP" or "Comic book TAR" or "Comic book 7z" or "Comic book RAR 5") {
            return (OfficeConversionTextFormattingKind.FlattenedRaster,
                "Preserves lettering as part of the raster pages in every output.");
        }
        if (source == "FictionBook 2") {
            if (target == "PDF") {
                return (OfficeConversionTextFormattingKind.FixedLayoutAppearance,
                    "Renders supported inline styling as fixed-layout PDF text. Unsupported FictionBook stylesheet rules produce a conversion warning.");
            }
            return (OfficeConversionTextFormattingKind.SyntaxSubset,
                "Retains supported inline emphasis, decoration and script. Unsupported FictionBook stylesheet rules produce a conversion warning.");
        }
        if (source == "Mobipocket and Kindle") {
            if (target == "EPUB") {
                return (OfficeConversionTextFormattingKind.SyntaxSubset,
                    "Preserves semantic chapter markup, supported KF8 stylesheets and inline styling, and embedded TrueType and OpenType fonts within size limits. Oversized fonts are reported as omissions.");
            }
            if (target == "PDF") {
                return (OfficeConversionTextFormattingKind.FixedLayoutAppearance,
                    "Renders supported chapter styling and local fonts. Unsupported resources and layout approximations are reported.");
            }
            return (OfficeConversionTextFormattingKind.SyntaxSubset,
                "Retains supported inline emphasis, decoration and script. The static output reports omitted Kindle styling.");
        }
        if (string.Equals(target, "SVG", StringComparison.Ordinal)) {
            return (OfficeConversionTextFormattingKind.VectorAppearance,
                "Preserves rendered font, color, weight, italic, decoration, and script appearance as SVG text and vector graphics; source-native editable semantics are not retained.");
        }
        if (target is "PNG" or "JPEG" or "TIFF" or "WebP") {
            return (OfficeConversionTextFormattingKind.FlattenedRaster,
                "Preserves rendered font styling as pixels; text, casing metadata, decoration variants, and script semantics are no longer editable.");
        }
        if (string.Equals(source, "PDF", StringComparison.Ordinal)) {
            return (OfficeConversionTextFormattingKind.ReconstructedFromFixedLayout,
                "Reconstructs supported text and formatting from PDF logical or positioned content; it cannot recover source-only font semantics absent from the PDF.");
        }
        if (source == "DjVu" && target == "PDF") {
            return (OfficeConversionTextFormattingKind.FixedLayoutAppearance,
                "Preserves scan appearance as page images, with searchable stored text and source word geometry; source font styling is not inferred.");
        }
        if (string.Equals(target, "PDF", StringComparison.Ordinal)) {
            return (OfficeConversionTextFormattingKind.FixedLayoutAppearance,
                "Preserves supported font styling as fixed-layout PDF text and graphics; conversion diagnostics identify source semantics the managed renderer approximates or omits.");
        }
        if (source is "Markdown" or "AsciiDoc" or "LaTeX" || target is "Markdown" or "AsciiDoc" or "LaTeX") {
            return (OfficeConversionTextFormattingKind.SyntaxSubset,
                "Preserves only emphasis, strike, script, and inline styling represented by the supported source and destination syntax profiles; arbitrary family, size, color, casing metadata, and underline variants are not portable.");
        }
        if (source is "MDB" or "ACCDB" && target is "MDB" or "ACCDB") {
            return (OfficeConversionTextFormattingKind.DataOnly,
                "Preserves qualified database fields and stored text values. Form and report typography is outside table-only conversion.");
        }
        if (source == "DBF/xBase") {
            return (OfficeConversionTextFormattingKind.DataOnly,
                "DBF carries typed table values, not document typography or layout; binary values become Base64, and DBF indexes, deletion flags and native schema metadata are not exported.");
        }
        if (source is "JSON" or "JSON Lines" or "YAML" or "XML" || target is "JSON" or "JSON Lines" or "YAML" or "XML") {
            return (OfficeConversionTextFormattingKind.DataOnly,
                "Structured data carries values, keys and nesting only; worksheet typography, styles and layout are not representable, and format-specific findings such as comments, tags and XML order are reported.");
        }
        if (source == "CSV" || target == "CSV") {
            return (OfficeConversionTextFormattingKind.DataOnly,
                "CSV and TSV carry values, delimiters, and records only; font family, size, color, emphasis, decoration, scripts, casing metadata, and layout are intentionally not representable.");
        }
        if (source == "OfficeIMO Markup") {
            return (OfficeConversionTextFormattingKind.EditableEquivalent,
                "Authors editable native typography, including family, size, color, emphasis, decoration, script, and casing, in the generated Office document; diagnostics identify profile-specific approximations and omissions.");
        }
        if (source is "ADF" or "Confluence" || target is "ADF" or "Confluence") {
            return (OfficeConversionTextFormattingKind.SyntaxSubset,
                "Preserves the text styling represented by the source and destination profiles; unsupported native decoration variants, arbitrary CSS presentation, and format-specific layout are reported or simplified.");
        }
        if (target == "HTML") {
            return (OfficeConversionTextFormattingKind.SemanticEquivalent,
                "Preserves representable font family, size, color, weight, italic, decoration, script, and casing semantics in HTML/CSS, with OfficeIMO metadata for richer native variants where supported.");
        }
        return (OfficeConversionTextFormattingKind.EditableEquivalent,
            "Preserves equivalent native font family, size, color, weight, italic, decoration, script, and casing semantics where the destination supports them; diagnostics identify approximations and omissions.");
    }

    private static string NormalizeExtension(string extension) {
        ArgumentException.ThrowIfNullOrWhiteSpace(extension);
        string value = extension.Trim();
        return (value.StartsWith(".", StringComparison.Ordinal) ? value : "." + value).ToLowerInvariant();
    }

    private static string EscapeMarkdown(string value) => (value ?? string.Empty)
        .Replace("\\", "\\\\").Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");

    private static string EscapeJson(string value) => (value ?? string.Empty)
        .Replace("\\", "\\\\").Replace("\"", "\\\"")
        .Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
}
