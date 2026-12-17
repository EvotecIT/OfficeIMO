using OfficeIMO.Markdown;
using OfficeIMO.Rtf;

namespace OfficeIMO.Rtf.Markdown;

/// <summary>Controls semantic conversion from Markdown into an OfficeIMO RTF document.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownRtfExportOptions : OfficeOutputOptions {
    private MarkdownLoadOptions _readerOptions = new MarkdownLoadOptions();
    private RtfSaveOptions _output = new RtfSaveOptions();

    /// <summary>Markdown reader options used for text the conversion parses again, such as table cells and definitions.</summary>
    public MarkdownLoadOptions ReaderOptions {
        get => _readerOptions;
        set => _readerOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Preserves raw HTML as visible text. Otherwise raw HTML is omitted with a diagnostic.</summary>
    public bool PreserveRawHtmlAsText { get; set; }

    /// <summary>Maximum nested Markdown list depth converted into RTF list levels. Default: 32.</summary>
    public int MaxListNestingDepth { get; set; } = 32;

    /// <summary>Maximum number of cells allocated for one converted Markdown table. Default: 100,000.</summary>
    public int MaxTableCells { get; set; } = 100_000;

    /// <summary>
    /// RTF writer settings, including the encoding, used when the conversion saves. The file conflict and output byte
    /// limit of this object replace the ones on this nested object for the call, and the conversion decides about loss.
    /// </summary>
    public RtfSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public MarkdownRtfExportOptions Clone() => (MarkdownRtfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkdownRtfExportOptions {
            ReaderOptions = _readerOptions.Clone(),
            PreserveRawHtmlAsText = PreserveRawHtmlAsText,
            MaxListNestingDepth = MaxListNestingDepth,
            MaxTableCells = MaxTableCells,
            Output = _output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("RTF");
        if (Progress != null) throw new ArgumentException("Markdown to RTF reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxListNestingDepth < 1) throw new ArgumentOutOfRangeException(nameof(MaxListNestingDepth), MaxListNestingDepth, "Maximum list nesting depth must be positive.");
        if (MaxTableCells < 1) throw new ArgumentOutOfRangeException(nameof(MaxTableCells), MaxTableCells, "Maximum table cells must be positive.");
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static MarkdownRtfExportOptions CreateEffective(MarkdownRtfExportOptions? options) {
        MarkdownRtfExportOptions effective = options?.Clone() ?? new MarkdownRtfExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective._output.LossPolicy = OfficeLossPolicy.Report;
        effective.Validate();
        return effective;
    }
}
