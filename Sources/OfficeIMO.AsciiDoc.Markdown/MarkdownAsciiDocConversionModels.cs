namespace OfficeIMO.AsciiDoc.Markdown;

/// <summary>Markdown-to-AsciiDoc conversion behavior.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownAsciiDocExportOptions : OfficeOutputOptions {
    private AsciiDocSaveOptions _output = new AsciiDocSaveOptions();

    /// <summary>Treats the first level-one heading as the AsciiDoc document title.</summary>
    public bool FirstLevelOneHeadingIsDocumentTitle { get; set; } = true;

    /// <summary>What to write for Markdown blocks AsciiDoc cannot express: their source as an AsciiDoc source block, or nothing.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; }

    /// <summary>
    /// AsciiDoc writer settings, including the encoding and line break, used when the conversion saves. A null
    /// <see cref="AsciiDocSaveOptions.NewLine"/> writes LF. The shared settings of
    /// this object (loss policy, file conflict, output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public AsciiDocSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>The line break the generated source uses.</summary>
    internal string LineBreak => _output.NewLine ?? "\n";

    /// <summary>Creates an independent copy.</summary>
    public MarkdownAsciiDocExportOptions Clone() => (MarkdownAsciiDocExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkdownAsciiDocExportOptions {
            FirstLevelOneHeadingIsDocumentTitle = FirstLevelOneHeadingIsDocumentTitle,
            UnsupportedContent = UnsupportedContent,
            Output = _output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("AsciiDoc");
        if (Progress != null) throw new ArgumentException("Markdown to AsciiDoc reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested writer options take this object's shared settings.</summary>
    internal static MarkdownAsciiDocExportOptions CreateEffective(MarkdownAsciiDocExportOptions? options) {
        MarkdownAsciiDocExportOptions effective = options?.Clone() ?? new MarkdownAsciiDocExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective.Validate();
        return effective;
    }
}

/// <summary>Diagnostic emitted while converting Markdown semantics to AsciiDoc.</summary>
public sealed class MarkdownAsciiDocConversionDiagnostic : IOfficeDiagnostic {
    internal MarkdownAsciiDocConversionDiagnostic(
        string code,
        OfficeDiagnosticSeverity severity,
        AsciiDocMarkdownConversionOutcome outcome,
        string feature,
        string message,
        MarkdownSourceSpan? sourceSpan) {
        Code = code;
        Severity = severity;
        Outcome = outcome;
        Feature = feature;
        Message = message;
        SourceSpan = sourceSpan;
    }

    /// <summary>Stable diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Conversion outcome.</summary>
    public AsciiDocMarkdownConversionOutcome Outcome { get; }

    /// <summary>Source feature.</summary>
    public string Feature { get; }

    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }

    /// <summary>Markdown source span when the input was parsed.</summary>
    public MarkdownSourceSpan? SourceSpan { get; }
}

/// <summary>Canonical AsciiDoc source and its lossless parsed document.</summary>
internal sealed class MarkdownToAsciiDocResult : OfficeConversionResult<AsciiDocDocument> {
    /// <summary>Gets the typed conversion report.</summary>
    public new MarkdownToAsciiDocReport Report => (MarkdownToAsciiDocReport)base.Report;

    internal MarkdownToAsciiDocResult(
        string source,
        AsciiDocDocument value,
        IReadOnlyList<MarkdownAsciiDocConversionDiagnostic> diagnostics)
        : base(value, new MarkdownToAsciiDocReport(source, diagnostics)) {
        Source = source ?? throw new ArgumentNullException(nameof(source));
    }

    /// <summary>Generated canonical AsciiDoc.</summary>
    public string Source { get; }

}

/// <summary>Markdown-to-AsciiDoc conversion diagnostics captured for one operation.</summary>
public sealed class MarkdownToAsciiDocReport : OfficeConversionReport {
    /// <summary>Exact canonical source produced by this conversion, before subsequent model edits or serialization.</summary>
    public string GeneratedSource { get; }

    internal MarkdownToAsciiDocReport(string generatedSource, IReadOnlyList<MarkdownAsciiDocConversionDiagnostic> diagnostics) : base("Markdown", "AsciiDoc") {
        GeneratedSource = generatedSource ?? throw new ArgumentNullException(nameof(generatedSource));
        NativeDiagnostics = Array.AsReadOnly((diagnostics ?? throw new ArgumentNullException(nameof(diagnostics))).ToArray());
        FidelityDiagnostics = Array.AsReadOnly(NativeDiagnostics.Select(static diagnostic =>
            new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.SourceSpan?.ToString(),
                "OfficeIMO.AsciiDoc.Markdown",
                diagnostic.Outcome switch {
                    AsciiDocMarkdownConversionOutcome.Converted => OfficeConversionLossKind.None,
                    AsciiDocMarkdownConversionOutcome.Omitted => OfficeConversionLossKind.Omission,
                    _ => OfficeConversionLossKind.Approximation
                })).ToArray());
    }

    /// <summary>Fallback and simplification diagnostics.</summary>
    public IReadOnlyList<MarkdownAsciiDocConversionDiagnostic> NativeDiagnostics { get; }

    /// <summary>Category-preserving conversion diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }

    /// <summary>True when at least one feature was not converted exactly.</summary>
    public override bool HasLoss => base.HasLoss || NativeDiagnostics.Any(static diagnostic => diagnostic.Outcome != AsciiDocMarkdownConversionOutcome.Converted);

    /// <summary>Throws when the conversion reported a lossy mapping.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("Markdown-to-AsciiDoc conversion reported one or more lossy mappings.", this);
}
