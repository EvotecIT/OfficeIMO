using OfficeIMO.Core.Internal;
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

    private OfficeHtmlDocumentOptions _documentOutput = new() { TitleFallback = "OfficeIMO PDF Export" };

    /// <summary>
    /// Creates positioned PDF review HTML with page geometry, images, links, and form widgets enabled.
    /// The output remains inert review HTML and never executes PDF actions or JavaScript.
    /// </summary>
    public static PdfHtmlExportOptions CreatePositionedReviewProfile(OfficeHtmlStyle style = OfficeHtmlStyle.Report) =>
        new() {
            Profile = PdfHtmlProfile.PositionedReview,
            Style = style,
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
    /// Semantic-read settings (page selection, pipeline and profile) used when exporting an opened
    /// <see cref="PdfCore.PdfDocument"/>. Pages are parsed with the settings the document was opened with.
    /// <see cref="PageSelector"/> overrides the configured <see cref="PdfCore.PdfLoadOptions.PageSelector"/> when both are
    /// supplied. This setting is not used when the source is already a <see cref="PdfCore.PdfDocumentReadResult"/>.
    /// </summary>
    public PdfCore.PdfLoadOptions ReadOptions {
        get => _readOptions;
        set => _readOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// The HTML document around the content: shell, title, language, stylesheet delivery, body class and line ending. Without a
    /// title the PDF's own title is used, then <see cref="OfficeHtmlDocumentOptions.TitleFallback"/>; without a language, the PDF's
    /// language. Positioned output always writes the CSS that places its content, whatever the stylesheet delivery.
    /// </summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Built-in stylesheet written when <see cref="OfficeHtmlDocumentOptions.DefaultStyles"/> is on.</summary>
    public OfficeHtmlStyle Style { get; set; } = OfficeHtmlStyle.Report;

    /// <summary>Colors and fonts that replace the ones of <see cref="Style"/>. Null keeps the stylesheet's own.</summary>
    public OfficeTheme? Theme { get; set; }

    /// <summary>
    /// Optional selected source pages, in selector order. When omitted, all pages are exported.
    /// </summary>
    public OfficePageSelector? PageSelector { get; set; }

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
    /// How images are written. <see cref="OfficeImageExportMode.Auto"/>, the default, and <see cref="OfficeImageExportMode.Embedded"/>
    /// write extracted images into the HTML and report an image that cannot be embedded;
    /// <see cref="OfficeImageExportMode.Placeholder"/> writes placeholders only and <see cref="OfficeImageExportMode.None"/> leaves
    /// images out. <see cref="OfficeImageExportMode.Files"/> is rejected.
    /// </summary>
    public OfficeImageExportMode ImageExportMode { get; set; }

    /// <summary>
    /// Maximum extracted image byte length that may be embedded into generated HTML. Set to null to disable this guard.
    /// </summary>
    public long? MaxEmbeddedImageBytes { get; set; } = 10L * 1024L * 1024L;

    /// <summary>
    /// Maximum UTF-16 characters retained by generated HTML. Unless it is set, the limit is 32 million or one million
    /// for each converted page, whichever is larger, up to 512 million. Set to null to disable this guard for trusted input.
    /// </summary>
    public int? MaxOutputCharacters {
        get => _maxOutputCharacters;
        set {
            _maxOutputCharacters = value;
            _maxOutputCharactersSet = true;
        }
    }

    private int? _maxOutputCharacters = DefaultMaxOutputCharacters;
    private bool _maxOutputCharactersSet;
    private const int DefaultMaxOutputCharacters = 32_000_000;

    // Embedded images and markup grow with the pages, so the default does too. A value the caller set stays the limit.
    internal void ScaleDefaultOutputLimit(int pageCount) {
        if (!_maxOutputCharactersSet)
            _maxOutputCharacters = (int)Math.Min(512_000_000L, Math.Max(DefaultMaxOutputCharacters, pageCount * 1_000_000L));
    }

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
        Style = Style,
        Theme = Theme,
        PageSelector = PageSelector,
        SharedPageReadingOrder = SharedPageReadingOrder,
        IncludeRunningContent = IncludeRunningContent,
        IncludeMetadata = IncludeMetadata,
        IncludeOutlines = IncludeOutlines,
        IncludePageContainers = IncludePageContainers,
        ImageExportMode = ImageExportMode,
        MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
        _maxOutputCharacters = _maxOutputCharacters,
        _maxOutputCharactersSet = _maxOutputCharactersSet,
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
        if (!Enum.IsDefined(typeof(OfficeHtmlStyle), Style)) throw new ArgumentOutOfRangeException(nameof(Style));
        if (!Enum.IsDefined(typeof(OfficeImageExportMode), ImageExportMode) || ImageExportMode == OfficeImageExportMode.Files)
            throw new ArgumentOutOfRangeException(nameof(ImageExportMode), ImageExportMode, "PDF to HTML writes images as Auto, Embedded, Placeholder or None.");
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

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static PdfHtmlExportOptions CreateEffective(PdfHtmlExportOptions? options, string? path = null) {
        PdfHtmlExportOptions effective = options?.Clone() ?? new PdfHtmlExportOptions();
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective.DocumentOutput, path, effective.FileConflict);
        return effective;
    }
}
