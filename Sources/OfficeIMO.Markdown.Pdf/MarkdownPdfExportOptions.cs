using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

/// <summary>
/// Options for converting OfficeIMO.Markdown documents to first-party PDF documents.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownPdfExportOptions {
    /// <summary>Rejects the converted artifact before publication when completed stages report loss.</summary>
    public bool FailOnLoss { get; set; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }
    internal bool PaginateFigures { get; set; }

    private global::OfficeIMO.OfficeLength _defaultImageWidth = global::OfficeIMO.OfficeLength.Points(320D);
    private global::OfficeIMO.OfficeLength _defaultImageHeight = global::OfficeIMO.OfficeLength.Points(180D);
    private int _maximumDataUriImageBytes = 5 * 1024 * 1024;
    private int _maximumRemoteImageBytes = 5 * 1024 * 1024;
    private PdfCore.PdfResourcePolicy _resourcePolicy = PdfCore.PdfResourcePolicy.CreateDefault();

    /// <summary>PDF creation options passed to the first-party PDF engine.</summary>
    public PdfCore.PdfCreateOptions? PdfOptions { get; set; }

    /// <summary>Optional Markdown default font family used by the first-party PDF engine.</summary>
    public string? FontFamily { get; set; }

    /// <summary>
    /// Built-in generated-text fallback groups applied by the Markdown PDF converter. Set to <see cref="PdfCore.PdfTextFallbackFeatures.None"/> for exact standard-font output.
    /// </summary>
    public PdfCore.PdfTextFallbackFeatures TextFallbacks { get; set; } = PdfCore.PdfTextFallbackFeatures.Default;

    internal bool ResourcePolicyAssigned { get; private set; }

    /// <summary>
    /// Host-resource policy. Defaults to balanced conversion: system fonts and bounded in-source resources are allowed and remote reads are denied.
    /// Local images are read only for a document loaded from a file, from that file's folder, unless a policy is assigned.
    /// </summary>
    public PdfCore.PdfResourcePolicy ResourcePolicy {
        get => _resourcePolicy;
        set {
            _resourcePolicy = value ?? throw new ArgumentNullException(nameof(value));
            ResourcePolicyAssigned = true;
        }
    }

    /// <summary>
    /// When true (the default), pages get a "Page N of M" footer. It applies when <see cref="PdfOptions"/> is not set;
    /// supplied PDF options keep their own header and footer settings. Set to false for documents without page numbers.
    /// </summary>
    public bool ShowPageNumbers { get; set; } = true;

    /// <summary>When true, supported image references are rendered. Resource access is still governed by <see cref="ResourcePolicy"/>.</summary>
    public bool IncludeImages { get; set; } = true;

    /// <summary>Opts into the built-in Word-like PDF theme before rendering Markdown blocks. Defaults to false.</summary>
    public bool ApplyDefaultTheme { get; set; }

    private MarkdownVisualTheme? _theme;
    private MarkdownPdfStyle? _style;

    /// <summary>
    /// Shared Markdown visual theme used to align PDF output with HTML and Word exporters.
    /// When set, this is translated into PDF-specific styling unless <see cref="Style"/> is also set.
    /// </summary>
    public MarkdownVisualTheme? Theme {
        get => _theme?.Clone();
        set => _theme = value?.Clone();
    }

    internal MarkdownVisualTheme? ThemeSnapshot => _theme?.Clone();

    /// <summary>
    /// PDF-specific layout and rendering style overrides. Preset selection belongs to <see cref="Theme"/> so
    /// HTML, PDF, and Word share one visual-theme catalog.
    /// </summary>
    public MarkdownPdfStyle? Style {
        get => _style?.Clone();
        set => _style = value?.Clone();
    }

    /// <summary>Use <c>theme</c>, <c>visualTheme</c>, <c>pdfTheme</c>, or equivalent front matter values as the visual profile when no explicit theme is set.</summary>
    public bool UseFrontMatterTheme { get; set; } = true;

    /// <summary>Create PDF outlines from supported Markdown headings.</summary>
    public bool CreateOutlineFromHeadings { get; set; } = true;

    /// <summary>Use common front matter keys such as title, author, subject, description, keywords, and tags as PDF metadata.</summary>
    public bool UseFrontMatterMetadata { get; set; } = true;

    /// <summary>Controls whether front matter is rendered as a document heading, a metadata table, or hidden from the PDF body.</summary>
    public MarkdownPdfFrontMatterRenderMode FrontMatterRenderMode { get; set; } = MarkdownPdfFrontMatterRenderMode.DocumentHeader;

    /// <summary>Use the first Markdown heading as PDF title metadata when no explicit or front matter title is available.</summary>
    public bool UseFirstHeadingAsTitle { get; set; } = true;

    /// <summary>Explicit PDF title metadata. When null, front matter or the first heading can be used.</summary>
    public string? Title { get; set; }

    /// <summary>Explicit PDF author metadata. When null, front matter author can be used.</summary>
    public string? Author { get; set; }

    /// <summary>Explicit PDF subject metadata. When null, front matter subject, description, or summary can be used.</summary>
    public string? Subject { get; set; }

    /// <summary>Explicit PDF keywords metadata. When null, front matter keywords or tags can be used.</summary>
    public string? Keywords { get; set; }

    /// <summary>Base directory used to resolve relative local image paths.</summary>
    public string? BaseDirectory { get; set; }

    /// <summary>When true and <see cref="BaseDirectory"/> is set, local image paths must resolve inside that directory.</summary>
    public bool RestrictLocalImagesToBaseDirectory { get; set; } = true;

    /// <summary>Maximum decoded byte length for a single data URI image.</summary>
    public int MaximumDataUriImageBytes {
        get => _maximumDataUriImageBytes;
        set {
            if (value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(value), "Maximum data URI image bytes must be positive.");
            }

            _maximumDataUriImageBytes = value;
        }
    }

    /// <summary>
    /// Optional resolver for HTTPS/HTTP Markdown images. When null, remote images are rendered as placeholders and recorded as warnings.
    /// </summary>
    public Func<Uri, byte[]?>? RemoteImageResolver { get; set; }

    /// <summary>Maximum byte length accepted from <see cref="RemoteImageResolver"/> for a single remote image.</summary>
    public int MaximumRemoteImageBytes {
        get => _maximumRemoteImageBytes;
        set {
            if (value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(value), "Maximum remote image bytes must be positive.");
            }

            _maximumRemoteImageBytes = value;
        }
    }

    /// <summary>Fallback image width when Markdown did not provide a width hint.</summary>
    public global::OfficeIMO.OfficeLength DefaultImageWidth {
        get => _defaultImageWidth;
        set {
            if (value <= global::OfficeIMO.OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(value), "Default image width must be a positive finite value.");
            }

            _defaultImageWidth = value;
        }
    }

    /// <summary>Fallback image height when Markdown did not provide a height hint.</summary>
    public global::OfficeIMO.OfficeLength DefaultImageHeight {
        get => _defaultImageHeight;
        set {
            if (value <= global::OfficeIMO.OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(value), "Default image height must be a positive finite value.");
            }

            _defaultImageHeight = value;
        }
    }

    /// <summary>
    /// Applies a high-level export profile by setting the Markdown PDF options that correspond to that profile.
    /// </summary>
    [PowerForge.Fluent.FluentMutator("Profile")]
    internal MarkdownPdfExportOptions UseProfile(PdfCore.PdfExportProfile profile) {
        switch (profile) {
            case PdfCore.PdfExportProfile.Faithful:
                IncludeImages = true;
                ApplyDefaultTheme = true;
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.DocumentHeader;
                break;
            case PdfCore.PdfExportProfile.Lightweight:
                IncludeImages = false;
                ApplyDefaultTheme = true;
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.DocumentHeader;
                break;
            case PdfCore.PdfExportProfile.PrintReady:
                IncludeImages = true;
                ApplyDefaultTheme = true;
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.DocumentHeader;
                break;
            case PdfCore.PdfExportProfile.TextOnly:
                IncludeImages = false;
                ApplyDefaultTheme = false;
                CreateOutlineFromHeadings = true;
                FrontMatterRenderMode = MarkdownPdfFrontMatterRenderMode.Hidden;
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported PDF export profile.");
        }

        return this;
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

    internal MarkdownPdfExportOptions CloneForConversion() {
        var clone = (MarkdownPdfExportOptions)MemberwiseClone();
        clone.Anchors = null;
        clone.Math = null;
        clone._theme = _theme?.Clone();
        clone._style = _style?.Clone();
        clone.ResourcePolicy = ResourcePolicy.Clone();
        clone.ResourcePolicyAssigned = ResourcePolicyAssigned;
        clone.Warnings = new List<MarkdownPdfExportWarning>();
        clone.Report = new PdfCore.PdfConversionReport();
        return clone;
    }

    /// <summary>Creates an independent copy of these conversion options.</summary>
    public MarkdownPdfExportOptions Clone() { var copy = CloneForConversion(); copy.PdfOptions = PdfOptions?.Clone(); return copy; }
}
