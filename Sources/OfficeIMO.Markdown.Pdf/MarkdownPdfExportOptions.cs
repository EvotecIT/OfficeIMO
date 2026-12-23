using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

/// <summary>
/// Options for converting OfficeIMO.Markdown documents to first-party PDF documents.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.Culture"/> formats the labels of charts drawn from fenced blocks; null keeps them invariant.
/// Other text is written as authored.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownPdfExportOptions : OfficeOutputOptions {
    internal System.Threading.CancellationToken CancellationToken { get; set; }
    internal bool PaginateFigures { get; set; }

    private global::OfficeIMO.OfficeLength _defaultImageWidth = global::OfficeIMO.OfficeLength.Points(320D);
    private global::OfficeIMO.OfficeLength _defaultImageHeight = global::OfficeIMO.OfficeLength.Points(180D);
    private PdfCore.PdfCreateOptions _pdfOptions;
    private MarkdownVisualTheme? _theme;
    private bool _themeFromProfile;
    private MarkdownPdfStyle? _style;

    /// <summary>Creates options with page numbers in the footer and a neutral page style.</summary>
    public MarkdownPdfExportOptions() {
        _pdfOptions = new PdfCore.PdfCreateOptions();
        _pdfOptions.PageSetup.Footer.Show = true;
    }

    /// <summary>
    /// PDF writer settings: page setup and footer, fonts (<see cref="PdfCore.PdfCreateOptions.FontFamily"/>), host resources
    /// (<see cref="PdfCore.PdfCreateOptions.ResourcePolicy"/>), text fallbacks, document metadata, encryption and compliance.
    /// A new instance shows "Page N of M" in the footer; set <c>PdfOptions.PageSetup.Footer.Show</c> to false for pages
    /// without numbers. Options assigned here keep their own footer settings. Page styling is neutral unless
    /// <see cref="PdfCore.PdfCreateOptions.Theme"/> or <see cref="Theme"/> is set. Set the output byte limit on
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/>, not on <see cref="PdfCore.PdfCreateOptions.MaxGeneratedOutputBytes"/>.
    /// </summary>
    /// <remarks>
    /// Local images are read only for a document loaded from a file, from that file's folder, while the resource policy
    /// keeps its default values. Metadata values set here take precedence over front matter and the first heading.
    /// </remarks>
    public PdfCore.PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>When true, supported image references are rendered. Resource access is still governed by the PDF options' resource policy.</summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>
    /// Shared Markdown visual theme used to align PDF output with HTML and Word exporters. Null keeps the page neutral,
    /// unless front matter or <see cref="PdfCore.PdfCreateOptions.Theme"/> selects a theme. Use
    /// <see cref="MarkdownVisualTheme.Default"/> for the built-in Word-like look.
    /// When set, this is translated into PDF-specific styling unless <see cref="Style"/> is also set. A profile's default
    /// theme is only a fallback after front matter and <see cref="PdfCore.PdfCreateOptions.Theme"/>, and is not returned here.
    /// </summary>
    public MarkdownVisualTheme? Theme {
        get => ThemeSnapshot;
        set {
            _theme = value?.Clone();
            _themeFromProfile = false;
        }
    }

    internal MarkdownVisualTheme? ThemeSnapshot => _themeFromProfile ? null : _theme?.Clone();

    internal MarkdownVisualTheme? ProfileThemeSnapshot => _themeFromProfile ? _theme?.Clone() : null;

    /// <summary>
    /// PDF-specific layout and rendering style overrides. Preset selection belongs to <see cref="Theme"/> so
    /// HTML, PDF, and Word share one visual-theme catalog.
    /// </summary>
    public MarkdownPdfStyle? Style {
        get => _style?.Clone();
        set => _style = value?.Clone();
    }

    /// <summary>Use <c>theme</c>, <c>visualTheme</c>, <c>pdfTheme</c>, or equivalent front matter values as the visual profile when no explicit theme is set.</summary>
    public bool ThemeFromFrontMatter { get; set; } = true;

    /// <summary>Create PDF outlines from supported Markdown headings.</summary>
    public bool CreateOutlineFromHeadings { get; set; } = true;

    /// <summary>
    /// Use common front matter keys such as title, author, subject, description, keywords, and tags as PDF metadata
    /// where <see cref="PdfCore.PdfCreateOptions.Properties"/> leaves a value null.
    /// </summary>
    public bool MetadataFromFrontMatter { get; set; } = true;

    /// <summary>Controls whether front matter is rendered as a document heading, a metadata table, or hidden from the PDF body.</summary>
    public MarkdownPdfFrontMatterRenderMode FrontMatterRenderMode { get; set; } = MarkdownPdfFrontMatterRenderMode.DocumentHeader;

    /// <summary>Use the first Markdown heading as PDF title metadata when no explicit or front matter title is available.</summary>
    public bool TitleFromFirstHeading { get; set; } = true;

    /// <summary>Base directory used to resolve relative local image paths.</summary>
    public string? BaseDirectory { get; set; }

    /// <summary>When true and <see cref="BaseDirectory"/> is set, local image paths must resolve inside that directory.</summary>
    public bool RestrictLocalImagesToBaseDirectory { get; set; } = true;

    /// <summary>Maximum decoded byte length for a single data URI image. Defaults to 5 MiB.</summary>
    public int MaxDataUriImageBytes { get; set; } = 5 * 1024 * 1024;

    /// <summary>
    /// Optional resolver for HTTPS/HTTP Markdown images. When null, remote images are rendered as placeholders and recorded as warnings.
    /// </summary>
    public Func<Uri, byte[]?>? RemoteImageResolver { get; set; }

    /// <summary>Maximum byte length accepted from <see cref="RemoteImageResolver"/> for a single remote image. Defaults to 5 MiB.</summary>
    public int MaxRemoteImageBytes { get; set; } = 5 * 1024 * 1024;

    /// <summary>Fallback image width when Markdown did not provide a width hint. Must be positive.</summary>
    public global::OfficeIMO.OfficeLength DefaultImageWidth {
        get => _defaultImageWidth;
        set => _defaultImageWidth = value;
    }

    /// <summary>Fallback image height when Markdown did not provide a height hint. Must be positive.</summary>
    public global::OfficeIMO.OfficeLength DefaultImageHeight {
        get => _defaultImageHeight;
        set => _defaultImageHeight = value;
    }

    /// <summary>
    /// Applies a high-level export profile by setting the Markdown PDF options that correspond to that profile.
    /// </summary>
    [PowerForge.Fluent.FluentMutator("Profile")]
    internal MarkdownPdfExportOptions UseProfile(OfficeConversionProfile profile) {
        switch (profile) {
            case OfficeConversionProfile.Faithful:
                IncludeImages = true;
                UseProfileTheme(MarkdownVisualTheme.Default());
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.DocumentHeader;
                break;
            case OfficeConversionProfile.Lightweight:
                IncludeImages = false;
                UseProfileTheme(MarkdownVisualTheme.Default());
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.DocumentHeader;
                break;
            case OfficeConversionProfile.PrintReady:
                IncludeImages = true;
                UseProfileTheme(MarkdownVisualTheme.Default());
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.DocumentHeader;
                break;
            case OfficeConversionProfile.TextOnly:
                IncludeImages = false;
                UseProfileTheme(null);
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.Hidden;
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported PDF export profile.");
        }

        return this;
    }

    // A profile supplies the default theme only when the caller has not chosen one, and only replaces its own choice.
    private void UseProfileTheme(MarkdownVisualTheme? theme) {
        if (_theme != null && !_themeFromProfile) return;
        _theme = theme;
        _themeFromProfile = theme != null;
    }

    /// <summary>Width taken by the panels currently open during an export, in points.</summary>
    internal double PanelReservedWidth { get; set; }

    /// <summary>Warnings recorded during the latest export.</summary>
    internal IList<MarkdownPdfExportWarning> Warnings { get; private set; } = new List<MarkdownPdfExportWarning>();

    /// <summary>
    /// Shared conversion report populated alongside <see cref="Warnings"/> for wrapper-friendly diagnostics.
    /// The report is cleared at the start of each export.
    /// </summary>
    internal PdfCore.PdfConversionReport Report { get; private set; } = new PdfCore.PdfConversionReport();

    internal MarkdownPdfConverterExtensions.AnchorContext? Anchors { get; set; }

    internal MarkdownPdfConverterExtensions.MathLayout? Math { get; set; }

    /// <summary>Creates an independent copy of these settings, including the PDF options. Diagnostics of earlier exports are not copied.</summary>
    public MarkdownPdfExportOptions Clone() => (MarkdownPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = (MarkdownPdfExportOptions)MemberwiseClone();
        CopyOutputOptionsTo(clone);
        clone._pdfOptions = _pdfOptions.Clone();
        clone._theme = _theme?.Clone();
        clone._themeFromProfile = _themeFromProfile;
        clone._style = _style?.Clone();
        clone.Anchors = null;
        clone.Math = null;
        clone.PanelReservedWidth = 0D;
        clone.Warnings = new List<MarkdownPdfExportWarning>();
        clone.Report = new PdfCore.PdfConversionReport();
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Markdown to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if (_pdfOptions.MaxGeneratedOutputBytes != null) {
            throw new ArgumentException("Set MaxOutputBytes on MarkdownPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        }
        if (!Enum.IsDefined(typeof(MarkdownPdfFrontMatterRenderMode), FrontMatterRenderMode)) throw new ArgumentOutOfRangeException(nameof(FrontMatterRenderMode));
        if (MaxDataUriImageBytes <= 0) throw new ArgumentOutOfRangeException(nameof(MaxDataUriImageBytes), "The data URI image byte limit must be positive.");
        if (MaxRemoteImageBytes <= 0) throw new ArgumentOutOfRangeException(nameof(MaxRemoteImageBytes), "The remote image byte limit must be positive.");
        if (!(_defaultImageWidth > global::OfficeIMO.OfficeLength.Zero)) throw new ArgumentOutOfRangeException(nameof(DefaultImageWidth), "Default image width must be a positive finite value.");
        if (!(_defaultImageHeight > global::OfficeIMO.OfficeLength.Zero)) throw new ArgumentOutOfRangeException(nameof(DefaultImageHeight), "Default image height must be a positive finite value.");
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static MarkdownPdfExportOptions CreateEffective(MarkdownPdfExportOptions? options) {
        MarkdownPdfExportOptions effective = (options ?? new MarkdownPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }
}
