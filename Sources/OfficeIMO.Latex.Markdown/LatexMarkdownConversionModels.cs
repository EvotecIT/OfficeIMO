using OfficeIMO.Drawing;

namespace OfficeIMO.Latex.Markdown;

/// <summary>Conversion outcome.</summary>
public enum LatexMarkdownConversionOutcome {
    /// <summary>Equivalent typed target semantics.</summary>
    Converted = 0,
    /// <summary>Useful but less expressive target semantics.</summary>
    Simplified,
    /// <summary>Original source retained visibly.</summary>
    SourceFallback,
    /// <summary>Source omitted.</summary>
    Omitted
}

/// <summary>Loss-aware conversion diagnostic.</summary>
public sealed class LatexMarkdownConversionDiagnostic {
    internal LatexMarkdownConversionDiagnostic(
        string code,
        LatexMarkdownConversionOutcome outcome,
        string feature,
        string message,
        LatexSourceSpan? latexSpan,
        MarkdownSourceSpan? markdownSpan = null) {
        Code = code;
        Outcome = outcome;
        Feature = feature;
        Message = message;
        LatexSpan = latexSpan;
        MarkdownSpan = markdownSpan;
    }
    /// <summary>Stable code.</summary>
    public string Code { get; }
    /// <summary>Conversion outcome.</summary>
    public LatexMarkdownConversionOutcome Outcome { get; }
    /// <summary>Source feature.</summary>
    public string Feature { get; }
    /// <summary>Explanation.</summary>
    public string Message { get; }
    /// <summary>LaTeX source span when converting from LaTeX.</summary>
    public LatexSourceSpan? LatexSpan { get; }
    /// <summary>Markdown source span when converting from Markdown.</summary>
    public MarkdownSourceSpan? MarkdownSpan { get; }
}

/// <summary>LaTeX-to-Markdown conversion behavior.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class LatexMarkdownExportOptions : OfficeOutputOptions {
    private MarkdownSaveOptions _output = new MarkdownSaveOptions();

    /// <summary>What to write for unsupported LaTeX content: its source as a LaTeX code block, or nothing.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; }

    /// <summary>Includes supported preamble facts in front matter.</summary>
    public bool IncludePreambleAsFrontMatter { get; set; } = true;

    /// <summary>
    /// Markdown writer settings, including the encoding and line break, used when the conversion saves. The shared settings of
    /// this object (loss policy, file conflict, output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public MarkdownSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public LatexMarkdownExportOptions Clone() => (LatexMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new LatexMarkdownExportOptions {
            UnsupportedContent = UnsupportedContent,
            IncludePreambleAsFrontMatter = IncludePreambleAsFrontMatter,
            Output = _output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown");
        if (Progress != null) throw new ArgumentException("LaTeX to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested writer options take this object's shared settings.</summary>
    internal static LatexMarkdownExportOptions CreateEffective(LatexMarkdownExportOptions? options) {
        LatexMarkdownExportOptions effective = options?.Clone() ?? new LatexMarkdownExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective.Validate();
        return effective;
    }
}

/// <summary>Markdown-to-LaTeX conversion behavior.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownLatexExportOptions : OfficeOutputOptions {
    private LatexSaveOptions _output = new LatexSaveOptions();

    /// <summary>Document class emitted in the preamble.</summary>
    public string DocumentClass { get; set; } = "article";

    /// <summary>Treats the first level-one heading as document title when no title metadata exists.</summary>
    public bool FirstHeadingIsTitle { get; set; } = true;

    /// <summary>What to write for Markdown content LaTeX cannot express: its source in a verbatim block, or nothing.</summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; }

    /// <summary>
    /// LaTeX writer settings, including the encoding and line break, used when the conversion saves. A null
    /// <see cref="LatexSaveOptions.NewLine"/> writes LF. The shared settings of
    /// this object (loss policy, file conflict, output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public LatexSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>The line break the generated source uses.</summary>
    internal string LineBreak => _output.NewLine ?? "\n";

    /// <summary>Creates an independent copy.</summary>
    public MarkdownLatexExportOptions Clone() => (MarkdownLatexExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkdownLatexExportOptions {
            DocumentClass = DocumentClass,
            FirstHeadingIsTitle = FirstHeadingIsTitle,
            UnsupportedContent = UnsupportedContent,
            Output = _output.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("LaTeX");
        if (Progress != null) throw new ArgumentException("Markdown to LaTeX reports no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        if (string.IsNullOrWhiteSpace(DocumentClass) || DocumentClass.Any(static character => !char.IsLetter(character))) {
            throw new ArgumentException("DocumentClass must be a simple alphabetic class name.", nameof(DocumentClass));
        }
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested writer options take this object's shared settings.</summary>
    internal static MarkdownLatexExportOptions CreateEffective(MarkdownLatexExportOptions? options) {
        MarkdownLatexExportOptions effective = options?.Clone() ?? new MarkdownLatexExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective.Validate();
        return effective;
    }
}

/// <summary>Markdown result from LaTeX.</summary>
internal sealed class LatexToMarkdownResult : OfficeConversionResult<MarkdownDocument> {
    /// <summary>Gets the typed conversion report.</summary>
    public new LatexToMarkdownReport Report => (LatexToMarkdownReport)base.Report;

    internal LatexToMarkdownResult(MarkdownDocument value, IReadOnlyList<LatexMarkdownConversionDiagnostic> diagnostics)
        : base(value, new LatexToMarkdownReport(diagnostics)) { }
}

/// <summary>Canonical LaTeX result from Markdown.</summary>
internal sealed class MarkdownToLatexResult : OfficeConversionResult<LatexDocument> {
    /// <summary>Gets the typed conversion report.</summary>
    public new MarkdownToLatexReport Report => (MarkdownToLatexReport)base.Report;

    internal MarkdownToLatexResult(string source, LatexDocument value, IReadOnlyList<LatexMarkdownConversionDiagnostic> diagnostics)
        : base(value, new MarkdownToLatexReport(source, diagnostics)) {
        Source = source ?? throw new ArgumentNullException(nameof(source));
    }
    /// <summary>Generated source.</summary>
    public string Source { get; }
}

/// <summary>LaTeX-to-Markdown conversion diagnostics captured for one operation.</summary>
public sealed class LatexToMarkdownReport : OfficeConversionReport {
    internal LatexToMarkdownReport(IReadOnlyList<LatexMarkdownConversionDiagnostic> diagnostics) : base("Latex", "Markdown") {
        NativeDiagnostics = Array.AsReadOnly((diagnostics ?? throw new ArgumentNullException(nameof(diagnostics))).ToArray());
        FidelityDiagnostics = CreateFidelityDiagnostics(NativeDiagnostics, "OfficeIMO.Latex.Markdown");
    }
    /// <summary>Loss, fallback, and omission diagnostics.</summary>
    public IReadOnlyList<LatexMarkdownConversionDiagnostic> NativeDiagnostics { get; }
    /// <summary>Category-preserving conversion diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <summary>True when at least one feature was not converted exactly.</summary>
    public override bool HasLoss => base.HasLoss || NativeDiagnostics.Any(static diagnostic => diagnostic.Outcome != LatexMarkdownConversionOutcome.Converted);
    /// <summary>Throws when the conversion reported a lossy mapping.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("LaTeX-to-Markdown conversion reported one or more lossy mappings.", this);

    internal static IReadOnlyList<OfficeDiagnostic> CreateFidelityDiagnostics(
        IReadOnlyList<LatexMarkdownConversionDiagnostic> diagnostics,
        string source) => Array.AsReadOnly(diagnostics.Select(diagnostic =>
            new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.LatexSpan?.ToString() ?? diagnostic.MarkdownSpan?.ToString(),
                source,
                diagnostic.Outcome switch {
                    LatexMarkdownConversionOutcome.Converted => OfficeConversionLossKind.None,
                    LatexMarkdownConversionOutcome.Omitted => OfficeConversionLossKind.Omission,
                    _ => OfficeConversionLossKind.Approximation
                })).ToArray());
}

/// <summary>Markdown-to-LaTeX conversion diagnostics captured for one operation.</summary>
public sealed class MarkdownToLatexReport : OfficeConversionReport {
    /// <summary>Exact canonical source produced by this conversion, before subsequent model edits or serialization.</summary>
    public string GeneratedSource { get; }

    internal MarkdownToLatexReport(string generatedSource, IReadOnlyList<LatexMarkdownConversionDiagnostic> diagnostics) : base("Markdown", "Latex") {
        GeneratedSource = generatedSource ?? throw new ArgumentNullException(nameof(generatedSource));
        NativeDiagnostics = Array.AsReadOnly((diagnostics ?? throw new ArgumentNullException(nameof(diagnostics))).ToArray());
        FidelityDiagnostics = LatexToMarkdownReport.CreateFidelityDiagnostics(NativeDiagnostics, "OfficeIMO.Latex.Markdown");
    }
    /// <summary>Loss, fallback, and omission diagnostics.</summary>
    public IReadOnlyList<LatexMarkdownConversionDiagnostic> NativeDiagnostics { get; }
    /// <summary>Category-preserving conversion diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <summary>True when at least one feature was not converted exactly.</summary>
    public override bool HasLoss => base.HasLoss || NativeDiagnostics.Any(static diagnostic => diagnostic.Outcome != LatexMarkdownConversionOutcome.Converted);
    /// <summary>Throws when the conversion reported a lossy mapping.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("Markdown-to-LaTeX conversion reported one or more lossy mappings.", this);
}
