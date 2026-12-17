using OfficeIMO.Markdown;
using OfficeIMO.Rtf;

namespace OfficeIMO.Rtf.Markdown;

/// <summary>Controls semantic conversion from an OfficeIMO RTF document into Markdown.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class RtfMarkdownExportOptions : OfficeOutputOptions {
    private MarkdownSaveOptions _output = new MarkdownSaveOptions();

    /// <summary>Includes RTF hidden text in generated Markdown.</summary>
    public bool IncludeHiddenText { get; set; }

    /// <summary>What to write for unsupported RTF block features: an HTML comment that names the feature, or nothing.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; }

    /// <summary>Creates an image path for each RTF image encountered during conversion.</summary>
    public Func<RtfImage, int, string>? ImagePathFactory { get; set; }

    /// <summary>Exports each RTF image payload to the path selected by <see cref="ImagePathFactory"/>.</summary>
    public Action<RtfImage, int, string>? ImageExporter { get; set; }

    /// <summary>
    /// Markdown writer settings, including the encoding and line break, used when the conversion saves. The shared settings of
    /// this object (loss policy, file conflict, output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public MarkdownSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy; the image callbacks are shared.</summary>
    public RtfMarkdownExportOptions Clone() => (RtfMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new RtfMarkdownExportOptions {
            IncludeHiddenText = IncludeHiddenText,
            UnsupportedContent = UnsupportedContent,
            ImagePathFactory = ImagePathFactory,
            ImageExporter = ImageExporter,
            Output = _output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown");
        if (Progress != null) throw new ArgumentException("RTF to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested writer options take this object's shared settings.</summary>
    internal static RtfMarkdownExportOptions CreateEffective(RtfMarkdownExportOptions? options) {
        RtfMarkdownExportOptions effective = options?.Clone() ?? new RtfMarkdownExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective.Validate();
        return effective;
    }
}
