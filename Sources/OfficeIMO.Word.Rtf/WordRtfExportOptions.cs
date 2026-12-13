using OfficeIMO.Rtf;

namespace OfficeIMO.Word.Rtf;

/// <summary>Controls Word-to-RTF conversion and the RTF output written by <c>SaveAsRtf</c>.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class WordRtfExportOptions : OfficeOutputOptions {
    private RtfSaveOptions _output = new RtfSaveOptions();

    /// <summary>
    /// RTF writer settings, including the encoding, used when the conversion saves. The file conflict and output byte
    /// limit of this object replace the ones on this nested object for the call, and the conversion decides about loss.
    /// </summary>
    public RtfSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public WordRtfExportOptions Clone() => (WordRtfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new WordRtfExportOptions { Output = _output.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("RTF");
        if (Progress != null) throw new ArgumentException("Word to RTF reports no progress, so Progress must stay null.", nameof(Progress));
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static WordRtfExportOptions CreateEffective(WordRtfExportOptions? options) {
        WordRtfExportOptions effective = options?.Clone() ?? new WordRtfExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective._output.LossPolicy = OfficeLossPolicy.Report;
        effective.Validate();
        return effective;
    }
}
