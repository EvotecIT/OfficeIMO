using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

/// <summary>
/// Controls conversion from an RTF document model to a first-party PDF document.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/>.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF; page limits live on
/// <see cref="PdfCore.PdfCreateOptions.MaxGeneratedPages"/>. RTF to PDF reports no progress and formats no
/// culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/>
/// must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class RtfPdfExportOptions : OfficeOutputOptions {
    /// <summary>Default number of distinct document font families allowed to probe installed system fonts.</summary>
    public static int DefaultMaxSystemFontFamilies => 32;

    private PdfCore.PdfCreateOptions _pdfOptions = new PdfCore.PdfCreateOptions();

    /// <summary>Creates RTF to PDF save options.</summary>
    public RtfPdfExportOptions() {
    }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    /// <summary>
    /// PDF writer settings, including the body font, resource policy, text fallbacks, metadata and generation limits.
    /// The converter works on a copy and applies the RTF page setup over its page settings. Page styling is neutral
    /// unless <see cref="PdfCore.PdfCreateOptions.Theme"/> is set.
    /// </summary>
    public PdfCore.PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    internal PdfCore.PdfConversionReport Report { get; } = new PdfCore.PdfConversionReport();
    internal HashSet<RtfParagraph> DiagnosedFrameParagraphs { get; } = new HashSet<RtfParagraph>();
    internal HashSet<RtfParagraph> DiagnosedBarTabParagraphs { get; } = new HashSet<RtfParagraph>();
    internal HashSet<RtfParagraph> DiagnosedRunningParagraphs { get; } = new HashSet<RtfParagraph>();
    // Prepared image occurrences belong to one normalized conversion. A conversion snapshot
    // deliberately starts a new cache so payloads never leak between conversions.
    internal Dictionary<RtfParagraph, Dictionary<int, PdfCore.PdfTextRun?>> PreparedRunningImages { get; }
        = new Dictionary<RtfParagraph, Dictionary<int, PdfCore.PdfTextRun?>>();

    /// <summary>The space in points that each paragraph laid out so far keeps below its text.</summary>
    internal Dictionary<RtfParagraph, double> SpacingAfterParagraphs { get; } = new Dictionary<RtfParagraph, double>();

    private Dictionary<RtfSection, IReadOnlyList<RtfHeaderFooter>>? _sectionHeaderFooters;

    /// <summary>
    /// Returns what <see cref="RtfDocument.GetEffectiveHeaderFooters(RtfSection)"/> does. That walks every section up to
    /// the requested one, so the conversion resolves all sections once.
    /// </summary>
    internal IReadOnlyList<RtfHeaderFooter> GetEffectiveHeaderFooters(RtfDocument document, RtfSection section) {
        if (_sectionHeaderFooters == null) {
            var sectionStories = new HashSet<RtfHeaderFooter>(document.Sections.SelectMany(item => item.HeaderFooters));
            var effective = new SortedDictionary<RtfHeaderFooterKind, RtfHeaderFooter>();
            foreach (RtfHeaderFooter story in document.HeaderFooters) {
                if (!sectionStories.Contains(story)) effective[story.Kind] = story;
            }
            var resolved = new Dictionary<RtfSection, IReadOnlyList<RtfHeaderFooter>>();
            IReadOnlyList<RtfHeaderFooter> stories = effective.Values.ToArray();
            foreach (RtfSection current in document.Sections) {
                if (current.HeaderFooters.Count > 0) {
                    foreach (RtfHeaderFooter story in current.HeaderFooters) effective[story.Kind] = story;
                    stories = effective.Values.ToArray();
                }
                resolved[current] = stories;
            }
            _sectionHeaderFooters = resolved;
        }
        return _sectionHeaderFooters[section];
    }

    /// <summary>
    /// Parts of the RTF document written to the PDF. Defaults to <see cref="RtfPdfContent.Default"/>: everything except
    /// hidden text.
    /// </summary>
    public RtfPdfContent Content { get; set; } = RtfPdfContent.Default;

    /// <summary>
    /// Optional converter for images that the shared Drawing-to-PDF pipeline should not draw itself. WMF and EMF pictures are drawn as vectors without it.
    /// The callback must return a raster payload supported by the shared Drawing-to-PDF pipeline, or null when it cannot convert the image.
    /// </summary>
    public Func<RtfImage, byte[]?>? ImageConverter { get; set; }

    /// <summary>Image width used when the RTF image declares neither a goal size nor a pixel size. Defaults to 144 points.</summary>
    public OfficeLength DefaultImageWidth { get; set; } = OfficeLength.Points(144);

    /// <summary>Image height used when the RTF image declares neither a goal size nor a pixel size. Defaults to 96 points.</summary>
    public OfficeLength DefaultImageHeight { get; set; } = OfficeLength.Points(96);

    /// <summary>
    /// Maximum number of distinct RTF font families allowed to trigger installed-font resolution.
    /// Additional families use dependency-free PDF fallbacks. Set to zero to disable system-font probes.
    /// </summary>
    public int MaxSystemFontFamilies { get; set; } = DefaultMaxSystemFontFamilies;

    /// <summary>Creates an independent copy of these settings, including the PDF writer settings.</summary>
    public RtfPdfExportOptions Clone() => (RtfPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new RtfPdfExportOptions {
            PdfOptions = PdfOptions.Clone(),
            Content = Content,
            ImageConverter = ImageConverter,
            DefaultImageWidth = DefaultImageWidth,
            DefaultImageHeight = DefaultImageHeight,
            MaxSystemFontFamilies = MaxSystemFontFamilies
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("RTF to PDF");
        if (Progress != null) throw new ArgumentException("RTF to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        if ((Content & ~RtfPdfContent.All) != 0) throw new ArgumentOutOfRangeException(nameof(Content), Content, "Content contains undefined parts.");
        if (DefaultImageWidth <= OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(nameof(DefaultImageWidth), "Default image width must be greater than zero.");
        }
        if (DefaultImageHeight <= OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(nameof(DefaultImageHeight), "Default image height must be greater than zero.");
        }
        if (MaxSystemFontFamilies < 0) throw new ArgumentOutOfRangeException(nameof(MaxSystemFontFamilies), "The system font family limit cannot be negative.");
        if (PdfOptions.MaxGeneratedOutputBytes != null) {
            throw new ArgumentException("Set MaxOutputBytes on RtfPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        }
    }

    internal bool Includes(RtfPdfContent part) => (Content & part) == part;

    /// <summary>The validated copy one conversion works on, with the PDF writer settings resolved.</summary>
    internal static RtfPdfExportOptions CreateEffective(RtfPdfExportOptions? options) {
        RtfPdfExportOptions effective = (options ?? new RtfPdfExportOptions()).Clone();
        effective.Validate();
        effective.PdfOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(effective.PdfOptions);
        effective.PdfOptions.MaxGeneratedOutputBytes = effective.MaxOutputBytes;
        return effective;
    }
}

/// <summary>Parts of an RTF document written to PDF.</summary>
[Flags]
public enum RtfPdfContent {
    /// <summary>Body text only.</summary>
    None = 0,
    /// <summary>Supported top-level and inline PNG and JPEG images.</summary>
    Images = 1,
    /// <summary>Tables, written as PDF tables.</summary>
    Tables = 2,
    /// <summary>Semantic header and footer paragraphs, written as PDF running content.</summary>
    HeaderFooters = 4,
    /// <summary>Footnote, endnote and annotation bodies referenced by runs, appended to the output.</summary>
    Notes = 8,
    /// <summary>The RTF title, author, subject and keywords, copied to the PDF document information.</summary>
    Metadata = 16,
    /// <summary>Runs marked hidden in the RTF.</summary>
    HiddenText = 32,
    /// <summary>Everything except hidden text (the default).</summary>
    Default = Images | Tables | HeaderFooters | Notes | Metadata,
    /// <summary>Everything, including hidden text.</summary>
    All = Default | HiddenText
}
