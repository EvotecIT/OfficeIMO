namespace OfficeIMO.Pdf;

/// <summary>
/// Options used when updating or flattening parsed AcroForm fields.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfFormFillerOptions : IPdfOperationCancellation {
    private PdfEmbeddedFontFamily? _appearanceFontFamily;
    private PdfEmbeddedFontFallbackSet? _appearanceFontFallbacks;
    private PdfConversionReport? _diagnosticsReport;
    private PdfReadOnlyFieldHandling _readOnlyFields;
    private string _diagnosticsConverter = "OfficeIMO.Pdf";

    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => Clone();

    /// <summary>Copies these settings with independent appearance-font configuration.</summary>
    /// <remarks>The registered diagnostics sink and operation cancellation token are retained.</remarks>
    public PdfFormFillerOptions Clone() {
        var clone = (PdfFormFillerOptions)MemberwiseClone();
        clone._appearanceFontFamily = _appearanceFontFamily?.Clone();
        clone._appearanceFontFallbacks = _appearanceFontFallbacks?.Clone();
        return clone;
    }

    /// <summary>
    /// When true, <see cref="PdfDocumentForms.Fill(IReadOnlyDictionary{string, string}, PdfFormFillerOptions?, System.Threading.CancellationToken)"/>
    /// paints the filled fields into page content and removes them. The default is false.
    /// </summary>
    public bool Flatten { get; set; }

    /// <summary>
    /// When true, values for fields the form does not have are left out and reported to the diagnostics of these options.
    /// The default is false, which rejects them.
    /// </summary>
    public bool SkipUnknownFields { get; set; }

    /// <summary>What to do with values for read-only fields. The default fills them.</summary>
    public PdfReadOnlyFieldHandling ReadOnlyFields {
        get => _readOnlyFields;
        set => _readOnlyFields = value is >= PdfReadOnlyFieldHandling.Fill and <= PdfReadOnlyFieldHandling.Reject
            ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "Unknown read-only field handling.");
    }

    /// <summary>Maximum XFDF source length in characters, or FDF file size in bytes, accepted before it is parsed.</summary>
    public int MaxXfdfDocumentCharacters { get; set; } = PdfFormDataSet.DefaultMaxXfdfDocumentCharacters;

    /// <summary>Maximum number of fields accepted from one XFDF or FDF document.</summary>
    public int MaxXfdfFields { get; set; } = PdfFormDataSet.DefaultMaxXfdfFields;

    /// <summary>Maximum aggregate length of values accepted from one XFDF or FDF document.</summary>
    public int MaxXfdfValueCharacters { get; set; } = PdfFormDataSet.DefaultMaxXfdfValueCharacters;

    /// <summary>
    /// When true, keeps the AcroForm /NeedAppearances flag set after filling fields for legacy viewers that ignore normal appearance streams.
    /// </summary>
    /// <remarks>The default is false because OfficeIMO synthesizes normal widget appearances during filling.</remarks>
    public bool KeepNeedAppearances { get; set; }

    /// <summary>
    /// Optional TrueType font family used to synthesize embedded Unicode text appearances when a parsed PDF does not already provide a reusable embedded appearance font.
    /// </summary>
    public PdfEmbeddedFontFamily? AppearanceFontFamily {
        get => _appearanceFontFamily?.Clone();
        set => _appearanceFontFamily = value?.Clone();
    }

    /// <summary>
    /// Optional prioritized fallback set used to synthesize embedded Unicode text appearances when the preferred appearance font cannot cover the field value.
    /// </summary>
    public PdfEmbeddedFontFallbackSet? AppearanceFontFallbacks {
        get => _appearanceFontFallbacks?.Clone();
        set => _appearanceFontFallbacks = value?.Clone();
    }

    internal PdfEmbeddedFontFamily? AppearanceFontFamilySnapshot => _appearanceFontFamily?.Clone();

    internal bool HasAppearanceFontFamily => _appearanceFontFamily != null;

    internal PdfEmbeddedFontFallbackSet? AppearanceFontFallbacksSnapshot => _appearanceFontFallbacks?.Clone();

    internal bool HasAppearanceFontFallbacks => _appearanceFontFallbacks != null;

    internal void AddTextDiagnostics(IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics) {
        if (_diagnosticsReport == null || diagnostics.Count == 0) {
            return;
        }

        _diagnosticsReport.AddTextDiagnostics(diagnostics, _diagnosticsConverter);
    }

    internal void AddFieldDiagnostic(string code, string fieldName, string message, OfficeConversionLossKind lossKind) =>
        _diagnosticsReport?.Add(new PdfConversionWarning(_diagnosticsConverter, code, fieldName, message, OfficeDiagnosticSeverity.Warning, lossKind));

    /// <summary>Copies these options for one of many records, whose diagnostics are collected on their own.</summary>
    internal PdfFormFillerOptions ForRecord(PdfConversionReport report) => Clone().ReportDiagnosticsTo(report, _diagnosticsConverter);

    internal void AddDiagnostics(PdfConversionReport report) => _diagnosticsReport?.AddRange(report.Warnings);

    internal void AddTextFallbackPlanDiagnostics(PdfTextFallbackPlan plan) {
        _diagnosticsReport?.AddTextFallbackPlanDiagnostics(plan, _diagnosticsConverter);
    }

    internal void AddTextShapingDiagnostics(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics) {
        if (_diagnosticsReport == null || diagnostics.Count == 0) {
            return;
        }

        _diagnosticsReport.AddTextShapingDiagnostics(diagnostics, _diagnosticsConverter);
    }

    internal void AddFontDiagnostics(IReadOnlyList<PdfFontEmbeddingDiagnostic> diagnostics) {
        if (_diagnosticsReport == null || diagnostics.Count == 0) {
            return;
        }

        _diagnosticsReport.AddFontDiagnostics(diagnostics, _diagnosticsConverter);
    }

    /// <summary>
    /// Registers a TrueType font family for synthesized text appearances.
    /// </summary>
    /// <param name="fontFamily">Font family to embed into synthesized appearance streams.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    [PowerForge.Fluent.FluentMutator("AppearanceFontFamily")]
    internal PdfFormFillerOptions UseAppearanceFontFamily(PdfEmbeddedFontFamily fontFamily) {
        Guard.NotNull(fontFamily, nameof(fontFamily));
        _appearanceFontFamily = fontFamily.Clone();
        return this;
    }

    /// <summary>
    /// Registers prioritized fallback fonts for synthesized text appearances.
    /// </summary>
    /// <param name="fallbackSet">Fallback set used when the preferred appearance font cannot cover the field value.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    [PowerForge.Fluent.FluentMutator("AppearanceFontFallbacks")]
    internal PdfFormFillerOptions UseAppearanceFontFallbacks(PdfEmbeddedFontFallbackSet fallbackSet) {
        Guard.NotNull(fallbackSet, nameof(fallbackSet));
        _appearanceFontFallbacks = fallbackSet.Clone();
        return this;
    }

    /// <summary>
    /// Records structured text diagnostics encountered while synthesizing form appearances.
    /// </summary>
    /// <param name="report">Mutable conversion report that receives missing-glyph, shaping, and embedded appearance-font diagnostics.</param>
    /// <param name="converter">Converter or adapter name to place on recorded warnings.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    /// <remarks>Diagnostics are reported in addition to the existing fail-closed exceptions.</remarks>
    public PdfFormFillerOptions ReportDiagnosticsTo(PdfConversionReport report, string converter = "OfficeIMO.Pdf") {
        Guard.NotNull(report, nameof(report));
        _diagnosticsReport = report;
        _diagnosticsConverter = string.IsNullOrWhiteSpace(converter) ? "OfficeIMO.Pdf" : converter;
        return this;
    }

    /// <summary>
    /// Registers a single regular TrueType or OpenType/CFF font face for synthesized text appearances.
    /// </summary>
    /// <param name="familyName">PDF font family name to expose in synthesized resources.</param>
    /// <param name="regular">Regular TrueType or OpenType/CFF font bytes.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    [PowerForge.Fluent.FluentMutator("AppearanceFont")]
    internal PdfFormFillerOptions UseAppearanceFont(string familyName, byte[] regular) {
        _appearanceFontFamily = new PdfEmbeddedFontFamily(familyName, regular);
        return this;
    }

    /// <summary>
    /// Registers a single regular TrueType or OpenType/CFF font file for synthesized text appearances.
    /// </summary>
    /// <param name="familyName">PDF font family name to expose in synthesized resources.</param>
    /// <param name="regularPath">Path to a regular TrueType or OpenType/CFF font file.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    [PowerForge.Fluent.FluentMutator("AppearanceFontFile")]
    internal PdfFormFillerOptions UseAppearanceFontFile(string familyName, string regularPath) {
        Guard.NotNullOrWhiteSpace(regularPath, nameof(regularPath));
        _appearanceFontFamily = PdfEmbeddedFontFamily.FromFiles(familyName, regularPath);
        return this;
    }
}
