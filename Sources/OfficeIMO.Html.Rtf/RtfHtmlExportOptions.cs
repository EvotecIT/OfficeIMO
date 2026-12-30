using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Controls RTF to semantic HTML conversion.
/// </summary>
/// <remarks>
/// RTF to HTML reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null, and formats no culture-dependent values,
/// so <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class RtfHtmlExportOptions : OfficeOutputOptions {
    private OfficeHtmlDocumentOptions _documentOutput = new();
    private HtmlUrlPolicy _urlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile();

    /// <summary>
    /// Creates a complete HTML document for a trusted OfficeIMO round trip, including document-level metadata. The output can contain private
    /// metadata and binary payloads and must not be published without sanitization.
    /// </summary>
    public static RtfHtmlExportOptions CreateRoundTripProfile() => new RtfHtmlExportOptions {
        ExportProfile = RtfHtmlExportProfile.DocumentRoundTrip,
        UrlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile(),
        IncludeRoundTripMetadata = true,
        ImageExportMode = OfficeImageExportMode.Embedded,
        MaxEmbeddedImageBytes = int.MaxValue
    };

    /// <summary>The kind of output the document is written as; written to the HTML so importers recognize it.</summary>
    public RtfHtmlExportProfile ExportProfile { get; set; }

    /// <summary>
    /// The HTML document around the content: shell, title, language, stylesheet delivery, body class and line ending. Without a
    /// title the RTF title is used, and without a language the RTF document's language.
    /// </summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Built-in stylesheet written when <see cref="OfficeHtmlDocumentOptions.DefaultStyles"/> is on.</summary>
    public OfficeHtmlStyle Style { get; set; } = OfficeHtmlStyle.WordLike;

    /// <summary>Colors and fonts that replace the ones of <see cref="Style"/>. Null keeps the stylesheet's own.</summary>
    public OfficeTheme? Theme { get; set; }

    /// <summary>
    /// Includes the RTF document properties, its title among them, when a full HTML document is requested.
    /// A title set in <see cref="DocumentOutput"/> is written either way.
    /// </summary>
    public bool IncludeMetadata { get; set; } = true;

    /// <summary>
    /// Prefers Outlook/Exchange HTML encapsulated in the RTF transport over its plain-text fallback.
    /// The encapsulated HTML is always reparsed through the bounded HTML reader and current URL policy.
    /// </summary>
    public bool PreferEncapsulatedHtml { get; set; } = true;

    /// <summary>
    /// URL policy applied to every hyperlink and caller-supplied image source written to HTML.
    /// The default is the restrictive web-only policy.
    /// </summary>
    public HtmlUrlPolicy UrlPolicy {
        get => _urlPolicy;
        set => _urlPolicy = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Includes private <c>data-officeimo-rtf-*</c> metadata used for trusted fidelity round trips.
    /// This can include encoded object and image payloads and is disabled by default.
    /// </summary>
    public bool IncludeRoundTripMetadata { get; set; }

    /// <summary>
    /// How images without a source from <see cref="ImageSourceResolver"/> are written. <see cref="OfficeImageExportMode.None"/>, the
    /// default, leaves them out and reports each one, so untrusted RTF puts no data URIs into a page;
    /// <see cref="OfficeImageExportMode.Auto"/> and <see cref="OfficeImageExportMode.Embedded"/> write them into the HTML. Other values
    /// are rejected.
    /// </summary>
    public OfficeImageExportMode ImageExportMode { get; set; } = OfficeImageExportMode.None;

    /// <summary>Maximum size of one embedded image in bytes. Defaults to 64 MiB; a larger image is left out with a warning.</summary>
    public long MaxEmbeddedImageBytes { get; set; } = 64L * 1024 * 1024;

    /// <summary>
    /// Optional callback that stores or maps an RTF image and returns its HTML source URL.
    /// Returned URLs are validated using <see cref="UrlPolicy"/>.
    /// </summary>
    public Func<RtfImage, string?>? ImageSourceResolver { get; set; }

    internal List<HtmlRtfConversionDiagnostic> Diagnostics { get; } = new List<HtmlRtfConversionDiagnostic>();

    /// <summary>The sources of the bullet pictures this conversion has resolved, which every item of a list repeats.</summary>
    internal Dictionary<RtfImage, string?> ListPictureSources { get; } = new Dictionary<RtfImage, string?>();

    /// <summary>Characters this conversion has written for bullet pictures.</summary>
    internal long ListPictureCharacters { get; set; }

    /// <summary>Shared cross-adapter fidelity and policy report for this conversion.</summary>
    internal RtfConversionReport ConversionReport { get; } = new RtfConversionReport();

    /// <summary>Shared HTML diagnostic report for cross-format aggregation.</summary>
    internal HtmlDiagnosticReport HtmlDiagnostics { get; } = new HtmlDiagnosticReport();

    /// <summary>Encoding used when the HTML is saved. Null writes UTF-8 without a byte-order mark.</summary>
    public System.Text.Encoding? Encoding { get; set; }

    /// <summary>Creates an independent copy without runtime diagnostics.</summary>
    public RtfHtmlExportOptions Clone() => (RtfHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new RtfHtmlExportOptions {
            ExportProfile = ExportProfile,
            DocumentOutput = DocumentOutput.Clone(),
            Style = Style,
            Theme = Theme,
            IncludeMetadata = IncludeMetadata,
            PreferEncapsulatedHtml = PreferEncapsulatedHtml,
            UrlPolicy = UrlPolicy.Clone(),
            IncludeRoundTripMetadata = IncludeRoundTripMetadata,
            ImageExportMode = ImageExportMode,
            MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
            ImageSourceResolver = ImageSourceResolver,
            Encoding = Encoding is { IsReadOnly: false } ? (System.Text.Encoding)Encoding.Clone() : Encoding
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("RTF to HTML");
        if (Progress != null) throw new ArgumentException("RTF to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(RtfHtmlExportProfile), ExportProfile)) throw new ArgumentOutOfRangeException(nameof(ExportProfile));
        if (!Enum.IsDefined(typeof(OfficeHtmlStyle), Style)) throw new ArgumentOutOfRangeException(nameof(Style));
        if (ImageExportMode is not (OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded or OfficeImageExportMode.None))
            throw new ArgumentOutOfRangeException(nameof(ImageExportMode), ImageExportMode, "RTF to HTML writes images as Auto, Embedded or None.");
        if (MaxEmbeddedImageBytes < 0) throw new ArgumentOutOfRangeException(nameof(MaxEmbeddedImageBytes));
        DocumentOutput.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static RtfHtmlExportOptions CreateEffective(RtfHtmlExportOptions? options, string? path = null) {
        RtfHtmlExportOptions effective = options?.Clone() ?? new RtfHtmlExportOptions();
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective.DocumentOutput, path, effective.FileConflict);
        return effective;
    }

    internal void AddDiagnostic(string code, string message, string? source = null, Exception? exception = null, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning, RtfConversionAction? action = null) {
        string? detail = exception == null ? null : exception.GetType().Name + ": " + exception.Message;
        var diagnostic = new HtmlRtfConversionDiagnostic(code, message, severity, source, detail, action);
        Diagnostics.Add(diagnostic);
        HtmlRtfConversionReportMapper.Add(ConversionReport, diagnostic);
        HtmlRtfConversionReportMapper.Add(HtmlDiagnostics, diagnostic);
    }
}
