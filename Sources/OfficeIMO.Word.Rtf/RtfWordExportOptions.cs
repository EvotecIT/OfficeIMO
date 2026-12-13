namespace OfficeIMO.Word.Rtf;

/// <summary>Controls RTF-to-Word conversion.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class RtfWordExportOptions : OfficeOutputOptions {
    /// <summary>Source path recorded in read diagnostics when converting a parsed read result.</summary>
    public string? SourcePath { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public RtfWordExportOptions Clone() => (RtfWordExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new RtfWordExportOptions { SourcePath = SourcePath };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Word");
        if (Progress != null) throw new ArgumentException("RTF to Word reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static RtfWordExportOptions CreateEffective(RtfWordExportOptions? options) {
        RtfWordExportOptions effective = options?.Clone() ?? new RtfWordExportOptions();
        effective.Validate();
        return effective;
    }
}
