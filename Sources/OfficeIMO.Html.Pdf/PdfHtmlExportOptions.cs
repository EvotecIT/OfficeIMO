using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>
/// Options for exporting parser-supported PDFs to HTML through the first-party OfficeIMO logical PDF model.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfHtmlExportOptions {
    /// <summary>Rejects fidelity loss before returning HTML or writing its destination.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Cancellation observed at page and export-summary boundaries.</summary>
    internal System.Threading.CancellationToken CancellationToken { get; set; }

    private OfficeHtmlDocumentOptions _documentOutput = new() {
        Title = "OfficeIMO PDF Export",
        Language = null,
        Theme = OfficeVisualThemeKind.Report,
        BodyClass = "officeimo-html officeimo-pdf-html"
    };

    /// <summary>Creates polished semantic PDF review HTML using the shared OfficeIMO document shell.</summary>
    public static PdfHtmlExportOptions CreateSemanticProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.Report) => new() {
        Profile = PdfHtmlProfile.Semantic,
        Theme = theme,
        IncludeDefaultStyles = true
    };

    /// <summary>
    /// Creates positioned PDF review HTML with page geometry, images, links, and form widgets enabled.
    /// The output remains inert review HTML and never executes PDF actions or JavaScript.
    /// </summary>
    public static PdfHtmlExportOptions CreatePositionedReviewProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.Report) => new() {
        Profile = PdfHtmlProfile.PositionedReview,
        Theme = theme,
        IncludeDefaultStyles = true,
        IncludeLinkAnnotations = true,
        IncludeFormWidgets = true
    };

    /// <summary>
    /// HTML export profile. Defaults to semantic HTML.
    /// </summary>
    public PdfHtmlProfile Profile { get; set; } = PdfHtmlProfile.Semantic;

    /// <summary>Preserve bold and italic styling in reflowed semantic text when the PDF style runs match it.</summary>
    public bool IncludeInlineEmphasis { get; set; }

    /// <summary>
    /// Canonical semantic-read settings used when exporting an opened <see cref="PdfCore.PdfDocument"/>.
    /// Null uses <see cref="PdfCore.PdfLoadOptions"/>. <see cref="PageRanges"/> overrides the configured
    /// <see cref="PdfCore.PdfLoadOptions.PageSelection"/> when both are supplied. This setting is ignored when the source
    /// is already a <see cref="PdfCore.PdfDocumentReadResult"/>.
    /// </summary>
    public PdfCore.PdfLoadOptions? ReadOptions { get; set; }

    /// <summary>Composed document-versus-fragment, theme, title, language, style, and newline settings.</summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Compatibility alias for <see cref="OfficeHtmlDocumentOptions.Theme"/>.</summary>
    public OfficeVisualThemeKind Theme { get => DocumentOutput.Theme; set => DocumentOutput.Theme = value; }

    /// <summary>
    /// Emit the shared responsive OfficeIMO theme and adapter presentation styles.
    /// Positioned output always retains the minimum structural CSS required to preserve source geometry.
    /// </summary>
    public bool IncludeDefaultStyles { get => DocumentOutput.IncludeDefaultStyles; set => DocumentOutput.IncludeDefaultStyles = value; }

    /// <summary>
    /// Optional selected source page ranges. When omitted, all pages are exported.
    /// </summary>
    public IReadOnlyList<PdfCore.PdfPageRange>? PageRanges { get; set; }

    /// <summary>
    /// Whether semantic HTML should use the shared crop-, rotation-, and column-aware logical reading order.
    /// Positioned review output always retains source geometry.
    /// </summary>
    public bool UseSharedPageReadingOrder { get; set; } = true;

    // Review HTML retains classified running content. Reflowable publication adapters can omit it.
    internal bool IncludeRunningContent { get; set; } = true;

    /// <summary>
    /// Emit document metadata into the HTML head and body where useful.
    /// </summary>
    public bool IncludeMetadata { get; set; } = true;

    /// <summary>
    /// Emit PDF outlines/bookmarks as inert HTML navigation metadata when available.
    /// </summary>
    public bool IncludeOutlines { get; set; } = true;

    /// <summary>
    /// Emit page containers and page number metadata.
    /// </summary>
    public bool IncludePageContainers { get; set; } = true;

    /// <summary>
    /// Emit readable image output for image XObjects discovered in the logical model.
    /// </summary>
    public bool IncludeImagePlaceholders { get; set; } = true;

    /// <summary>
    /// Controls whether images are emitted as placeholders or embedded data URI image elements when extracted bytes are available.
    /// </summary>
    public PdfHtmlImageExportMode ImageExportMode { get; set; } = PdfHtmlImageExportMode.EmbeddedDataUri;

    /// <summary>
    /// Maximum extracted image byte length that may be embedded into generated HTML. Set to null to disable this guard.
    /// </summary>
    public long? MaxEmbeddedImageBytes { get; set; } = 10L * 1024L * 1024L;

    /// <summary>
    /// Maximum UTF-16 characters retained by generated HTML. Defaults to 32 million; set to null to disable this guard for trusted input.
    /// </summary>
    public int? MaximumOutputCharacters { get; set; } = 32_000_000;

    /// <summary>Maximum annotation-action comparisons per conversion and estimated inline placement work per page.</summary>
    public long MaximumAnnotationMatchWork { get; set; } = 1_000_000;

    /// <summary>
    /// Include link annotations. Semantic HTML places safe links on their text when possible and emits separate entries
    /// for other annotations. Positioned HTML emits positioned link frames.
    /// </summary>
    public bool IncludeLinkAnnotations { get; set; }

    /// <summary>
    /// Emit AcroForm widget placeholders. Semantic output emits a form-fields section; positioned output emits positioned form field frames.
    /// </summary>
    public bool IncludeFormWidgets { get; set; }

    /// <summary>Include PDF text that is invisible in the rendered page in the searchable appearance overlay. Defaults to false.</summary>
    public bool IncludeInvisibleTextInAppearanceOverlay { get; set; }

    /// <summary>
    /// Emit a complete HTML document with doctype, html, head, and body wrappers.
    /// </summary>
    public bool EmitDocumentShell { get => DocumentOutput.EmitDocumentShell; set => DocumentOutput.EmitDocumentShell = value; }

    /// <summary>
    /// HTML document title used when PDF metadata does not provide one.
    /// </summary>
    public string DocumentTitleFallback {
        get => DocumentOutput.Title ?? "OfficeIMO PDF Export";
        set => DocumentOutput.Title = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Language override for the HTML root. Null preserves the PDF catalog language.</summary>
    public string? Language { get => DocumentOutput.Language; set => DocumentOutput.Language = value; }

    /// <summary>Newline sequence used by generated HTML.</summary>
    public string NewLine { get => DocumentOutput.NewLine; set => DocumentOutput.NewLine = value; }

    internal PdfCore.PdfConversionReport Report { get; } = new PdfCore.PdfConversionReport();
    internal PdfCore.PdfDocument? VisualSource { get; set; }
    // In-process consumers can collect screened image bytes separately from the semantic markup.
    internal Func<byte[], string, string?>? RegisterImageAsset { get; set; }
    internal int EmittedImagePlaceholderCount { get; set; }

    internal PdfHtmlExportOptions CloneForConversion() => new() {
        FailOnLoss = FailOnLoss,
        CancellationToken = CancellationToken,
        VisualSource = VisualSource,
        RegisterImageAsset = RegisterImageAsset,
        Profile = Profile,
        ReadOptions = ReadOptions?.Clone(),
        DocumentOutput = DocumentOutput.Clone(),
        PageRanges = PageRanges?.ToArray(),
        UseSharedPageReadingOrder = UseSharedPageReadingOrder,
        IncludeRunningContent = IncludeRunningContent,
        IncludeMetadata = IncludeMetadata,
        IncludeOutlines = IncludeOutlines,
        IncludePageContainers = IncludePageContainers,
        IncludeImagePlaceholders = IncludeImagePlaceholders,
        ImageExportMode = ImageExportMode,
        MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
        MaximumOutputCharacters = MaximumOutputCharacters,
        MaximumAnnotationMatchWork = MaximumAnnotationMatchWork,
        IncludeLinkAnnotations = IncludeLinkAnnotations,
        IncludeInlineEmphasis = IncludeInlineEmphasis,
        IncludeFormWidgets = IncludeFormWidgets,
        IncludeInvisibleTextInAppearanceOverlay = IncludeInvisibleTextInAppearanceOverlay,
    };

    internal void Validate() {
        if (!Enum.IsDefined(typeof(PdfHtmlProfile), Profile)) {
            throw new ArgumentOutOfRangeException(nameof(Profile), Profile, "PDF HTML profile is not supported.");
        }
        DocumentOutput.Validate();
        if (MaxEmbeddedImageBytes.HasValue && MaxEmbeddedImageBytes.Value < 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxEmbeddedImageBytes), "Maximum embedded image bytes cannot be negative.");
        }
        if (MaximumOutputCharacters.HasValue && MaximumOutputCharacters.Value <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaximumOutputCharacters), "Maximum output characters must be positive.");
        }
        if (MaximumAnnotationMatchWork <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaximumAnnotationMatchWork), "Maximum annotation matching work must be positive.");
        }
    }
}
