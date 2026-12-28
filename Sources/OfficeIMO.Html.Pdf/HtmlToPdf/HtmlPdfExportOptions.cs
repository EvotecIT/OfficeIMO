using DrawingCore = OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>
/// Controls direct HTML layout and PDF generation.
/// Layout, resource, page, and safety settings are inherited from <see cref="HtmlRenderOptions"/>.
/// </summary>
/// <example>
/// <code>
/// var options = new HtmlPdfExportOptions {
///     PageSize = OfficePageSizes.A4,
///     Margins = HtmlRenderMargins.All(32),
///     DefaultFontFamily = "Arial"
/// };
/// using var pdf = HtmlConversionDocument.Parse(html).ToPdf(options);
/// </code>
/// </example>
[PowerForge.Fluent.Fluent]
public sealed class HtmlPdfExportOptions : HtmlRenderOptions, IHtmlPrintRenderOptions {
    private int _maxOutlinedTextCharactersPerRun = 16_384;
    private int _maxOutlinedTextPathCommands = 1_000_000;
    private double? _printLayoutWidthCssPixels;
    private PdfCore.PdfCreateOptions _documentOptions = new PdfCore.PdfCreateOptions {
        CompressContentStreams = true,
        TextShapingMode = PdfCore.PdfTextShapingMode.LatinLigatures
    }.EnableTaggedPdfCatalogMarkers();

    internal HtmlRenderResourceResolver? EmbeddedPackageResourceResolver { get; set; }
    internal HtmlUrlPolicy? EmbeddedPackageHostResourceUrlPolicy { get; set; }
    // Retain the container resolver identity so a caller's later replacement remains authoritative.
    internal HtmlRenderResourceResolver? EmbeddedPackageConfiguredResourceResolver { get; set; }
    internal HtmlRenderResourceResolver? EmbeddedPackageHostResourceResolver { get; set; }
    // Image export wraps shared options; the retained container policy stays authoritative.
    internal bool PreservesHtmlResourcePolicy { get; private set; }
    internal global::OfficeIMO.OfficePageSize? PrintOutputPageSize { get; set; }
    // One approved library-selected face snapshot supplies both layout and PDF paint.
    internal PdfCore.PdfEmbeddedFontFamily? LibrarySelectedDefaultFontFamily { get; set; }
    // The PDF size limit of a PDF-encoder request; image encoders keep their own byte budget.
    internal long? PdfOutputByteLimit { get; set; }
    /// <summary>Creates direct paged HTML-to-PDF options using the standard defaults.</summary>
    public HtmlPdfExportOptions() {
        Mode = HtmlRenderMode.Paged;
        UrlPolicy = HtmlUrlPolicy.CreateHyperlinkProfile();
        UsesBrowserBodyMargin = true;
        UsesBrowserBlockSpacing = true;
    }

    /// <summary>
    /// Creates PDF-capable options from shared HTML rendering settings without changing their layout mode.
    /// PDF conversion enforces paged layout on its own conversion snapshot.
    /// </summary>
    /// <param name="renderOptions">Shared settings used by PNG, SVG, and PDF rendering.</param>
    /// <remarks>Generic rendering settings are intersected with the PDF hyperlink policy so caller restrictions are preserved. PDF-specific snapshots preserve their explicitly configured URL policy.</remarks>
    public HtmlPdfExportOptions(HtmlRenderOptions renderOptions) : base(renderOptions) {
        if (renderOptions is HtmlPdfExportOptions pdfOptions) {
            CopyPdfSettingsFrom(pdfOptions);
        } else {
            UrlPolicy = HtmlUrlPolicy.Intersect(UrlPolicy, HtmlUrlPolicy.CreateHyperlinkProfile());
        }
    }

    /// <summary>
    /// Converts supported standard HTML inputs, text areas, and selects into interactive AcroForm fields.
    /// Disable this to retain the shared renderer's static control paint in the PDF.
    /// </summary>
    public bool InteractiveFormControls { get; set; } = true;

    /// <summary>
    /// Checks the tagged PDF and the source it came from for accessibility gaps (missing document language, images
    /// without an accessible name, structure problems) and adds each one to the conversion report as an
    /// <c>HtmlPdfAccessibility*</c> diagnostic. Errors count as failures, so <see cref="OfficeLossPolicy.Fail"/> refuses
    /// the PDF. This is a bounded structural check, not PDF/UA certification.
    /// </summary>
    public bool CheckAccessibility { get; set; }

    /// <summary>Optional caller-supplied modification date for generated Formula MathML associated files.</summary>
    /// <remarks>Ordinary PDF does not invent a date. Archival profiles requiring embedded-file dates
    /// must receive an explicit value. Formula associated files require PDF 2.0 unless the selected
    /// PDF/A-3 profile permits them in PDF 1.7.</remarks>
    public DateTimeOffset? MathMlSourceModificationDate { get; set; }

    /// <summary>
    /// Fits visible layout overflow, including fixed-width descendants and tables, into a
    /// uniform CSS print page. Clipped descendants and paint-only shadows do not widen the
    /// layout. Fitting retains the physical CSS media context and uses bounded reflow.
    /// Named and page-specific rules require
    /// an explicit fitting width. Set to false to retain unscaled print layout. An explicit
    /// <see cref="PrintLayoutWidthCssPixels"/> takes precedence.
    /// </summary>
    public bool AutoFitWidePrintContent { get; set; } = true;

    /// <summary>
    /// Optional wider CSS layout width for print-to-page fitting. The PDF keeps <see cref="HtmlRenderOptions.PageSize"/>
    /// as its physical size while the paged layout is uniformly reduced to fit its width.
    /// CSS media queries and responsive resource selection continue to use <see cref="HtmlRenderOptions.ViewportWidth"/>.
    /// When <see cref="HtmlRenderOptions.HonorCssPageRules"/> is true, the resolved authored page
    /// size and margins remain the physical PDF geometry while the content is reduced to fit its
    /// printable width. The requested width must exceed that printable width.
    /// </summary>
    public double? PrintLayoutWidthCssPixels {
        get => _printLayoutWidthCssPixels;
        set => _printLayoutWidthCssPixels = value;
    }

    /// <summary>
    /// Maximum UTF-16 characters expanded into vector font outlines for one rendered text run.
    /// Raise this only for trusted documents with unusually long unbroken text.
    /// </summary>
    public int MaxOutlinedTextCharactersPerRun {
        get => _maxOutlinedTextCharactersPerRun;
        set => _maxOutlinedTextCharactersPerRun = value;
    }

    /// <summary>
    /// Maximum path commands generated by text outlines across one PDF conversion.
    /// </summary>
    public int MaxOutlinedTextPathCommands {
        get => _maxOutlinedTextPathCommands;
        set => _maxOutlinedTextPathCommands = value;
    }

    /// <summary>
    /// PDF writer settings used for the generated document: file version, tagging, compliance groundwork, output intents,
    /// encryption, metadata, the host-resource policy (<see cref="PdfCore.PdfCreateOptions.ResourcePolicy"/>), font
    /// fallbacks, text shaping and the body font (<see cref="PdfCore.PdfCreateOptions.FontFamily"/>).
    /// </summary>
    /// <remarks>
    /// Conversion works on a snapshot of this value. Pages take their size and margins from
    /// <see cref="HtmlRenderOptions.PageSize"/> and <see cref="HtmlRenderOptions.Margins"/>, so page size and margins set
    /// here are rejected. <see cref="HtmlRenderOptions.DefaultFontFamily"/> stays the CSS family list used for layout.
    /// To embed a caller-supplied font for default text, register it with
    /// <see cref="PdfCore.PdfCreateOptions.RegisterNamedFontFamily"/> and set <see cref="PdfCore.PdfCreateOptions.FontFamily"/>
    /// to its name; a name that is not registered is rejected.
    /// Metadata values set here replace the HTML document's own title, author, subject and keywords.
    /// When <c>PdfOptions.TextShapingProvider</c> is set it is used for both layout and PDF text;
    /// otherwise the inherited <c>TextShapingProvider</c> is. Limit the PDF size with
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/>, not <see cref="PdfCore.PdfCreateOptions.MaxGeneratedOutputBytes"/>.
    /// The default instance uses the balanced shared <see cref="PdfCore.PdfResourcePolicy.CreateDefault"/> policy and
    /// Latin ligature shaping.
    /// </remarks>
    public PdfCore.PdfCreateOptions PdfOptions {
        get => _documentOptions;
        set => _documentOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent options snapshot, including nested PDF and resource options.</summary>
    public new HtmlPdfExportOptions Clone() => (HtmlPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => new HtmlPdfExportOptions(this);

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (_printLayoutWidthCssPixels.HasValue && (_printLayoutWidthCssPixels.Value <= 0D
            || double.IsNaN(_printLayoutWidthCssPixels.Value) || double.IsInfinity(_printLayoutWidthCssPixels.Value))) {
            throw new ArgumentOutOfRangeException(nameof(PrintLayoutWidthCssPixels), "PrintLayoutWidthCssPixels must be a positive finite width.");
        }
        if (_maxOutlinedTextCharactersPerRun <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxOutlinedTextCharactersPerRun), "MaxOutlinedTextCharactersPerRun must be positive.");
        }
        if (_maxOutlinedTextPathCommands <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxOutlinedTextPathCommands), "MaxOutlinedTextPathCommands must be positive.");
        }
        // Content placed in a document works with that document's own settings, and so do the frames and SVG images inside it.
        if (FlowPlacement != null || FrameDepth > 0 || SvgForeignObjectDepth > 0) return;
        if (PdfOptions.HasExplicitPageSize || PdfOptions.HasExplicitMargins) {
            throw new ArgumentException("HTML-to-PDF pages use the PageSize and Margins of the HTML options; PdfOptions page size and margins are not supported.", nameof(PdfOptions));
        }
        if (PdfOptions.FontFamily is { Length: > 0 } fontFamily && !PdfOptions.NamedFontFamilies.ContainsKey(fontFamily)) {
            throw new ArgumentException("PdfOptions.FontFamily '" + fontFamily + "' is not registered. Register the font with PdfOptions.RegisterNamedFontFamily, or set DefaultFontFamily to use an installed font.", nameof(PdfOptions));
        }
        if (PdfOptions.MaxGeneratedOutputBytes != null) {
            throw new ArgumentException("Set MaxOutputBytes on HtmlPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        }
    }

    // The host-resource policy, fallbacks and shaping mode belong to PdfOptions; conversion code reads them here.
    internal PdfCore.PdfResourcePolicy ResourcePolicy => PdfOptions.ResourcePolicy;
    internal PdfCore.PdfTextFallbackFeatures TextFallbacks => PdfOptions.TextFallbacks;
    internal PdfCore.PdfTextShapingMode TextShapingMode => PdfOptions.TextShapingMode;

    /// <summary>The embedded family registered under <see cref="PdfCore.PdfCreateOptions.FontFamily"/>, if any.</summary>
    internal PdfCore.PdfEmbeddedFontFamily? ConfiguredFontFamily =>
        PdfOptions.FontFamily is { Length: > 0 } name && PdfOptions.NamedFontFamilies.TryGetValue(name, out PdfCore.PdfEmbeddedFontFamily? family)
            ? family
            : null;

    /// <summary>The validated copy one conversion works on.</summary>
    internal static HtmlPdfExportOptions CreateEffective(HtmlPdfExportOptions? options) {
        HtmlPdfExportOptions effective = (options ?? new HtmlPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }

    /// <summary>Gets a snapshot of the active HTML resource policy.</summary>
    public HtmlPdfResourcePolicySummary ResourcePolicySummary => HtmlPdfResourcePolicySummary.From(this);

    /// <summary>
    /// Creates options for PNG, JPEG, TIFF, WebP or SVG render requests from shared render options.
    /// Text is measured and painted through the PDF engine, while the URL and resource policy of
    /// <paramref name="source"/> stays authoritative instead of the resource policy on <see cref="PdfOptions"/>.
    /// PDF-capable options are returned unchanged.
    /// </summary>
    /// <param name="source">Shared render options, or null for the defaults.</param>
    public static HtmlPdfExportOptions ForImageExport(HtmlRenderOptions? source) {
        if (source is HtmlPdfExportOptions pdf) return pdf;
        HtmlRenderOptions shared = source ?? new HtmlRenderOptions();
        return new HtmlPdfExportOptions(shared) { UrlPolicy = shared.UrlPolicy.Clone(), PreservesHtmlResourcePolicy = true };
    }

    bool IHtmlPrintRenderOptions.UsesPrintResourcePolicy => !PreservesHtmlResourcePolicy;

    HtmlRenderOptions IHtmlPrintRenderOptions.PrepareRenderOptions(HtmlRenderRequest request) =>
        HtmlPdfRenderedConverter.PrepareNonPdfOptions(request);

    IReadOnlyList<string> IHtmlPrintRenderOptions.RetainConfiguredDefaultFonts(OfficeFontFaceCollection fonts,
        HtmlResourceSession resources, HtmlDiagnosticReport diagnostics, CancellationToken cancellationToken) =>
        HtmlPdfRenderedConverter.RetainConfiguredDefaultFonts(fonts, this, resources, diagnostics, cancellationToken);

    bool IHtmlPrintRenderOptions.AllowsDocumentSystemFontFamilies =>
        ResourcePolicy.AllowSystemFontEmbedding && ResourcePolicy.AllowDocumentFontEmbedding;

    bool IHtmlPrintRenderOptions.TryPrepareLibraryFontMetrics(IEnumerable<HtmlRenderVisual> flow,
        IEnumerable<(string Text, OfficeFontInfo Font)> marginRequirements, OfficeFontFaceCollection fonts,
        HtmlResourceSession resources, HtmlDiagnosticReport diagnostics, CancellationToken cancellationToken) =>
        HtmlPdfRenderedConverter.TryPrepareLibraryFontMetrics(flow, marginRequirements, fonts, this, resources,
            diagnostics, cancellationToken);

    HtmlRenderRequest IHtmlPrintRenderOptions.PrepareSiteBundleRequest(HtmlSiteBundle bundle, HtmlRenderRequest request) =>
        HtmlSiteBundlePdfExtensions.Prepare(bundle, request);

    bool IHtmlPrintRenderOptions.AllowsEmbeddedPackageResources => ResourcePolicy.AllowEmbeddedPackageResources;

    HtmlRenderResourceResolver? IHtmlPrintRenderOptions.EmbeddedPackageResourceResolver {
        get => EmbeddedPackageResourceResolver;
        set => EmbeddedPackageResourceResolver = value;
    }

    HtmlUrlPolicy? IHtmlPrintRenderOptions.EmbeddedPackageHostResourceUrlPolicy {
        get => EmbeddedPackageHostResourceUrlPolicy;
        set => EmbeddedPackageHostResourceUrlPolicy = value;
    }

    HtmlRenderResourceResolver? IHtmlPrintRenderOptions.EmbeddedPackageConfiguredResourceResolver {
        get => EmbeddedPackageConfiguredResourceResolver;
        set => EmbeddedPackageConfiguredResourceResolver = value;
    }

    HtmlRenderResourceResolver? IHtmlPrintRenderOptions.EmbeddedPackageHostResourceResolver {
        get => EmbeddedPackageHostResourceResolver;
        set => EmbeddedPackageHostResourceResolver = value;
    }

    private void CopyPdfSettingsFrom(HtmlPdfExportOptions source) {
        PreservesHtmlResourcePolicy = source.PreservesHtmlResourcePolicy;
        LibrarySelectedDefaultFontFamily = source.LibrarySelectedDefaultFontFamily;
        PdfOutputByteLimit = source.PdfOutputByteLimit;
        InteractiveFormControls = source.InteractiveFormControls;
        CheckAccessibility = source.CheckAccessibility;
        MathMlSourceModificationDate = source.MathMlSourceModificationDate;
        PrintLayoutWidthCssPixels = source.PrintLayoutWidthCssPixels;
        AutoFitWidePrintContent = source.AutoFitWidePrintContent;
        PrintOutputPageSize = source.PrintOutputPageSize;
        MaxOutlinedTextCharactersPerRun = source.MaxOutlinedTextCharactersPerRun;
        MaxOutlinedTextPathCommands = source.MaxOutlinedTextPathCommands;
        PdfOptions = source.PdfOptions.Clone();
        EmbeddedPackageResourceResolver = source.EmbeddedPackageResourceResolver;
        EmbeddedPackageHostResourceUrlPolicy = source.EmbeddedPackageHostResourceUrlPolicy?.Clone();
        EmbeddedPackageConfiguredResourceResolver = source.EmbeddedPackageConfiguredResourceResolver;
        EmbeddedPackageHostResourceResolver = source.EmbeddedPackageHostResourceResolver;
    }
}
