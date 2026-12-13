namespace OfficeIMO.Html;

/// <summary>
/// Controls semantic HTML to RTF conversion.
/// </summary>
/// <remarks>
/// HTML to RTF reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null, and formats no culture-dependent values,
/// so <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class HtmlRtfExportOptions : OfficeOutputOptions {
    private HtmlUrlPolicy _urlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile();
    private OfficeIMO.Rtf.RtfSaveOptions _saveOptions = new();

    /// <summary>
    /// Creates a bounded offline profile for untrusted HTML ingestion.
    /// </summary>
    /// <remarks>
    /// The HTML/RTF bridge does not fetch external resources. This profile adds conservative
    /// structural limits while preserving the same shared OfficeIMO HTML conversion path.
    /// Callers can relax individual limits when their ingestion boundary is more trusted.
    /// </remarks>
    /// <value>A new <see cref="HtmlRtfExportOptions"/> instance configured for untrusted HTML.</value>
    public static HtmlRtfExportOptions UntrustedDefaults => new HtmlRtfExportOptions {
        MaxHtmlNodes = 10000,
        MaxHtmlDepth = 64,
        IgnoreInsignificantWhitespace = true,
        PreserveUnknownTagsAsText = false
    };

    /// <summary>Base URI used to resolve relative hyperlinks and image sources.</summary>
    public Uri? BaseUri { get; set; }

    /// <summary>URL policy used before hyperlinks are materialized into RTF content.</summary>
    public HtmlUrlPolicy UrlPolicy {
        get => _urlPolicy;
        set => _urlPolicy = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Optional separate policy for image sources. When omitted, <see cref="UrlPolicy"/> is used.</summary>
    public HtmlUrlPolicy? ResourceUrlPolicy { get; set; }

    /// <summary>Preserves unknown element names as bracketed text markers instead of treating them as transparent containers.</summary>
    public bool PreserveUnknownTagsAsText { get; set; }

    /// <summary>When enabled, text nodes made only of whitespace are ignored outside preformatted elements.</summary>
    public bool IgnoreInsignificantWhitespace { get; set; } = true;

    /// <summary>
    /// When true, bounded positioned and floating HTML regions are retained as editable native RTF paragraph frames.
    /// </summary>
    public bool ImportEditableLayoutRegions { get; set; } = true;

    /// <summary>
    /// Optional maximum number of parsed HTML element and text nodes allowed for a conversion operation.
    /// When exceeded, conversion stops with <see cref="HtmlRtfConversionLimitException"/> and an error diagnostic.
    /// </summary>
    public int? MaxHtmlNodes { get; set; }

    /// <summary>
    /// Optional maximum parsed HTML element nesting depth allowed for a conversion operation.
    /// When exceeded, conversion stops with <see cref="HtmlRtfConversionLimitException"/> and an error diagnostic.
    /// </summary>
    public int? MaxHtmlDepth { get; set; }

    internal List<HtmlRtfConversionDiagnostic> Diagnostics { get; } = new List<HtmlRtfConversionDiagnostic>();

    /// <summary>Shared cross-adapter fidelity and policy report for this conversion.</summary>
    internal RtfConversionReport ConversionReport { get; } = new RtfConversionReport();

    /// <summary>Shared HTML diagnostic report for cross-format aggregation.</summary>
    internal HtmlDiagnosticReport HtmlDiagnostics { get; } = new HtmlDiagnosticReport();

    /// <summary>RTF writer settings used when the converted document is saved.</summary>
    public OfficeIMO.Rtf.RtfSaveOptions SaveOptions {
        get => _saveOptions;
        set => _saveOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Encoding used when the RTF is saved. Null uses the RTF writer default.</summary>
    public System.Text.Encoding? Encoding { get; set; }

    /// <summary>Creates an independent copy without runtime diagnostics.</summary>
    public HtmlRtfExportOptions Clone() => (HtmlRtfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new HtmlRtfExportOptions {
            BaseUri = BaseUri,
            UrlPolicy = UrlPolicy.Clone(),
            ResourceUrlPolicy = ResourceUrlPolicy?.Clone(),
            PreserveUnknownTagsAsText = PreserveUnknownTagsAsText,
            IgnoreInsignificantWhitespace = IgnoreInsignificantWhitespace,
            ImportEditableLayoutRegions = ImportEditableLayoutRegions,
            MaxHtmlNodes = MaxHtmlNodes,
            MaxHtmlDepth = MaxHtmlDepth,
            SaveOptions = new OfficeIMO.Rtf.RtfSaveOptions {
                IncludeGenerator = SaveOptions.IncludeGenerator,
                IncludeHtmlEncapsulation = SaveOptions.IncludeHtmlEncapsulation,
                MaterializeStyleFormatting = SaveOptions.MaterializeStyleFormatting,
                DefaultFontName = SaveOptions.DefaultFontName,
                MaximumCharacters = SaveOptions.MaximumCharacters
            },
            Encoding = Encoding
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("HTML to RTF");
        if (Progress != null) throw new ArgumentException("HTML to RTF reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxHtmlNodes < 1) throw new ArgumentOutOfRangeException(nameof(MaxHtmlNodes));
        if (MaxHtmlDepth < 1) throw new ArgumentOutOfRangeException(nameof(MaxHtmlDepth));
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static HtmlRtfExportOptions CreateEffective(HtmlRtfExportOptions? options) {
        HtmlRtfExportOptions effective = options?.Clone() ?? new HtmlRtfExportOptions();
        effective.Validate();
        return effective;
    }

    internal HtmlUrlPolicy GetResourceUrlPolicy() => ResourceUrlPolicy ?? UrlPolicy;
}
