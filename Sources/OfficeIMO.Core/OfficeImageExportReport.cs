using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Aggregate diagnostics and fidelity status for one or more image-export results.
/// </summary>
public sealed class OfficeImageExportReport : OfficeConversionReport {
    /// <summary>Creates an aggregate report from result diagnostics.</summary>
    public OfficeImageExportReport(IEnumerable<OfficeImageExportResult> results) : this(Snapshot(results)) { }

    private static OfficeImageExportResult[] Snapshot(IEnumerable<OfficeImageExportResult> results) {
        ArgumentNullException.ThrowIfNull(results);
        OfficeImageExportResult[] snapshot = results.ToArray();
        if (snapshot.Any(result => result == null)) throw new ArgumentException("Results cannot contain null entries.", nameof(results));
        return snapshot;
    }

    private OfficeImageExportReport(OfficeImageExportResult[] results) : this(
        results.SelectMany(result => result.Diagnostics.Select(diagnostic => OfficeImageExportDiagnostics.WithFormat(diagnostic, result.Source))).ToArray(),
        results.Length,
        results.Select(result => result.Source ?? "Image").Distinct().Count() == 1 ? results[0].Source ?? "Image" : "Image",
        results.Select(result => result.Format).Distinct().Count() == 1 ? results[0].Format.ToString() : "Images",
        results.Length == 1 ? results[0].SavedPath : null) { }

    internal OfficeImageExportReport(IEnumerable<OfficeDiagnostic> diagnostics, int resultCount) : this(
        (diagnostics ?? throw new ArgumentNullException(nameof(diagnostics))).ToArray(), resultCount, "Image", "Images", null) { }

    private OfficeImageExportReport(OfficeDiagnostic[] diagnostics, int resultCount, string source, string target, string? outputPath)
        : base(source, target, outputPath, resultCount, diagnostics: diagnostics.Select(diagnostic => OfficeImageExportDiagnostics.WithFormat(diagnostic, source))) {
        ResultCount = resultCount;
    }

    /// <summary>Number of exported results represented by the report.</summary>
    public int ResultCount { get; }

    /// <summary>True when at least one source feature was omitted or replaced.</summary>
    public bool HasOmissions => Diagnostics.Any(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);

    /// <summary>True when at least one requested operation or part failed.</summary>
    public bool HasFailures => Diagnostics.Any(diagnostic =>
        diagnostic.LossKind == OfficeConversionLossKind.Failure ||
        diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    /// <summary>
    /// True when a diagnostic reports an approximation, omission or failure, including an error that carries no loss kind,
    /// so <see cref="OfficeLossPolicy.Fail"/> refuses an image that could not be produced as requested.
    /// </summary>
    public override bool HasLoss => base.HasLoss || HasFailures;

    /// <summary>Returns this report with the file a save wrote.</summary>
    internal OfficeImageExportReport WithSavedOutput(string path) => (OfficeImageExportReport)WithOutputPath(path);

    /// <summary>Throws when any export diagnostic represents fidelity loss.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("Image export reported fidelity loss. Inspect Diagnostics.", this);
}
