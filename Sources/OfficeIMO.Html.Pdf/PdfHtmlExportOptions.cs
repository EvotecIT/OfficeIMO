using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>
/// Options for exporting parser-supported PDFs to HTML through the first-party OfficeIMO logical PDF model.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>;
/// <see cref="OfficeLossPolicy.Fail"/> rejects fidelity loss before HTML is returned or written.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the UTF-8 HTML that is written. PDF to HTML reports no
/// progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfHtmlExportOptions : OfficeOutputOptions {
    private PdfCore.PdfLoadOptions _readOptions = new();

    /// <summary>Cancellation observed at page and export-summary boundaries.</summary>
    internal System.Threading.CancellationToken CancellationToken { get; set; }

    private OfficeHtmlDocumentOptions _documentOutput = new() {
        Title = "OfficeIMO PDF Export",
        Language = null,
        Theme = OfficeVisualThemeKind.Report,
        BodyClass = "officeimo-html officeimo-pdf-html"
    };

    /// <summary>Creates polished semantic PDF review HTML using the shared OfficeIMO document shell.</summary>
    public static PdfHtmlExportOptions CreateSemanticProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.Report) {
        var options = new PdfHtmlExportOptions { Profile = PdfHtmlProfile.Semantic };
        options.DocumentOutput.Theme = theme;
        options.DocumentOutput.IncludeDefaultStyles = true;
        return options;
    }

    /// <summary>
    /// Creates positioned PDF review HTML with page geometry, images, links, and form widgets enabled.
    /// The output remains inert review HTML and never executes PDF actions or JavaScript.
    /// </summary>
    public static PdfHtmlExportOptions CreatePositionedReviewProfile(OfficeVisualThemeKind theme = OfficeVisualThemeKind.Report) {
        var options = new PdfHtmlExportOptions {
            Profile = PdfHtmlProfile.PositionedReview,
            IncludeLinkAnnotations = true,
            IncludeFormWidgets = true
        };
        options.DocumentOutput.Theme = theme;
        options.DocumentOutput.IncludeDefaultStyles = true;
        return options;
    }

    /// <summary>
    /// HTML export profile. Defaults to semantic HTML.
    /// </summary>
    public PdfHtmlProfile Profile { get; set; } = PdfHtmlProfile.Semantic;

    /// <summary>Preserve bold and italic styling in reflowed semantic text when the PDF style runs match it.</summary>
    public bool IncludeInlineEmphasis { get; set; }

    /// <summary>
    /// Semantic-read settings (page selection, pipeline and profile) used when exporting an opened
    /// <see cref="PdfCore.PdfDocument"/>. Pages are parsed with the settings the document was opened with.
    /// <see cref="PageRanges"/> overrides the configured <see cref="PdfCore.PdfLoadOptions.PageSelection"/> when both are
    /// supplied. This setting is not used when the source is already a <see cref="PdfCore.PdfDocumentReadResult"/>.
    /// </summary>
    public PdfCore.PdfLoadOptions ReadOptions {
        get => _readOptions;
        set => _readOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Document-versus-fragment shell, theme, default styles, fallback title, language and newline settings.
    /// The title is used when PDF metadata does not provide one. Positioned output always retains the minimum structural
    /// CSS required to preserve source geometry, even without default styles.
    /// </summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Optional selected source page ranges. When omitted, all pages are exported.
    /// </summary>
    public IReadOnlyList<PdfCore.PdfPageRange>? PageRanges { get; set; }

    /// <summary>
    /// Whether semantic HTML should use the shared crop-, rotation-, and column-aware logical reading order.
    /// Positioned review output always retains source geometry.
    /// </summary>
    public bool SharedPageReadingOrder { get; set; } = true;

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
    public int? MaxOutputCharacters { get; set; } = 32_000_000;

    /// <summary>Maximum annotation-action comparisons per conversion and estimated inline placement work per page.</summary>
    public long MaxAnnotationMatchWork { get; set; } = 1_000_000;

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

    // HTML document title used when PDF metadata does not provide one.
    internal string DocumentTitleFallback => DocumentOutput.Title ?? "OfficeIMO PDF Export";

    internal PdfCore.PdfConversionReport Report { get; } = new PdfCore.PdfConversionReport();
    internal PdfCore.PdfDocument? VisualSource { get; set; }
    // In-process consumers can collect screened image bytes separately from the semantic markup.
    internal Func<byte[], string, string?>? RegisterImageAsset { get; set; }
    internal int EmittedImagePlaceholderCount { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfHtmlExportOptions Clone() => (PdfHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        PdfHtmlExportOptions copy = CloneForConversion();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    // Keeps the in-process conversion state (cancellation, visual source, image sink) with the copy.
    internal PdfHtmlExportOptions CloneForConversion() => new() {
        LossPolicy = LossPolicy,
        CancellationToken = CancellationToken,
        VisualSource = VisualSource,
        RegisterImageAsset = RegisterImageAsset,
        Profile = Profile,
        ReadOptions = ReadOptions.Clone(),
        DocumentOutput = DocumentOutput.Clone(),
        PageRanges = PageRanges?.ToArray(),
        SharedPageReadingOrder = SharedPageReadingOrder,
        IncludeRunningContent = IncludeRunningContent,
        IncludeMetadata = IncludeMetadata,
        IncludeOutlines = IncludeOutlines,
        IncludePageContainers = IncludePageContainers,
        IncludeImagePlaceholders = IncludeImagePlaceholders,
        ImageExportMode = ImageExportMode,
        MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
        MaxOutputCharacters = MaxOutputCharacters,
        MaxAnnotationMatchWork = MaxAnnotationMatchWork,
        IncludeLinkAnnotations = IncludeLinkAnnotations,
        IncludeInlineEmphasis = IncludeInlineEmphasis,
        IncludeFormWidgets = IncludeFormWidgets,
        IncludeInvisibleTextInAppearanceOverlay = IncludeInvisibleTextInAppearanceOverlay,
    };

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PDF to HTML");
        if (Progress != null) throw new ArgumentException("PDF to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(PdfHtmlProfile), Profile)) {
            throw new ArgumentOutOfRangeException(nameof(Profile), Profile, "PDF HTML profile is not supported.");
        }
        DocumentOutput.Validate();
        if (MaxEmbeddedImageBytes.HasValue && MaxEmbeddedImageBytes.Value < 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxEmbeddedImageBytes), "Maximum embedded image bytes cannot be negative.");
        }
        if (MaxOutputCharacters.HasValue && MaxOutputCharacters.Value <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxOutputCharacters), "Maximum output characters must be positive.");
        }
        if (MaxAnnotationMatchWork <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxAnnotationMatchWork), "Maximum annotation matching work must be positive.");
        }
    }
}
