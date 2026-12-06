using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Collects shared PDF conversion warnings from one adapter run.
/// </summary>
public sealed class PdfConversionReport : OfficeConversionReport {
    private readonly List<PdfConversionWarning> _warnings = new();
    private readonly List<PdfConversionReport> _linkedReports = new();
    private readonly IReadOnlyList<PdfConversionWarning> _readOnlyWarnings;
    private IReadOnlyList<PdfConversionWarning>? _mergedWarnings;
    private long _mergedVersion;
    private long _version;
    private long _recorded;
    private bool _isReadOnly;

    /// <summary>Creates an empty mutable report for one in-progress converter operation.</summary>
    public PdfConversionReport() {
        _readOnlyWarnings = _warnings.AsReadOnly();
    }

    /// <summary>True when this report is a frozen result snapshot and can no longer be modified.</summary>
    public bool IsReadOnly => _isReadOnly;

    /// <summary>Warnings recorded by the converter in production order.</summary>
    public IReadOnlyList<PdfConversionWarning> Warnings {
        get {
            if (_linkedReports.Count == 0) {
                return _readOnlyWarnings;
            }

            // The merged view is rebuilt only after this report or a linked report changes. A caller that kept an
            // earlier view keeps its contents, because a change produces a new list instead of editing the old one.
            long version = Version;
            if (_mergedWarnings != null && _mergedVersion == version) {
                return _mergedWarnings;
            }

            int capacity = _warnings.Count;
            foreach (PdfConversionReport report in _linkedReports) {
                capacity += report.Warnings.Count;
            }

            var warnings = new List<PdfConversionWarning>(capacity);
            warnings.AddRange(_warnings);
            foreach (PdfConversionReport report in _linkedReports) {
                warnings.AddRange(report.Warnings);
            }

            _mergedWarnings = warnings.AsReadOnly();
            _mergedVersion = version;
            return _mergedWarnings;
        }
    }

    // Every change increments the changed report's own counter and no counter decreases, so the sum over this
    // report and its linked reports changes whenever anything visible through Warnings changes.
    private long Version {
        get {
            long version = _version;
            foreach (PdfConversionReport report in _linkedReports) {
                version += report.Version;
            }

            return version;
        }
    }

    /// <summary>True when at least one warning was recorded.</summary>
    public bool HasWarnings {
        get {
            if (_warnings.Count > 0) {
                return true;
            }

            foreach (PdfConversionReport report in _linkedReports) {
                if (report.HasWarnings) {
                    return true;
                }
            }

            return false;
        }
    }

    /// <summary>True when at least one error-severity warning was recorded.</summary>
    public bool HasErrors => Warnings.Any(static warning => warning.Severity == PdfConversionWarningSeverity.Error);

    /// <summary>True when conversion reported an approximation, omission, failure, or unassessed fidelity.</summary>
    public override bool HasLoss => Warnings.Any(static warning => warning.LossKind != OfficeConversionLossKind.None);

    /// <summary>Gets category-preserving diagnostics for composed conversion routes.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => Array.AsReadOnly(
        Warnings.Select(static warning => warning.ToFidelityDiagnostic()).ToArray());

    /// <summary>
    /// High-level fidelity outcome derived from the structured warnings. Declared font-family and
    /// bounded typography substitutions are distinguished from other lossy or unsupported behavior.
    /// </summary>
    public PdfConversionFidelityStatus FidelityStatus {
        get {
            PdfConversionWarning[] lossWarnings = Warnings
                .Where(static warning => warning.LossKind != OfficeConversionLossKind.None)
                .ToArray();
            if (lossWarnings.Length == 0) {
                return PdfConversionFidelityStatus.Faithful;
            }
            if (lossWarnings.Any(static warning => warning.Severity == PdfConversionWarningSeverity.Error ||
                warning.LossKind == OfficeConversionLossKind.Omission || warning.LossKind == OfficeConversionLossKind.Failure)) {
                return PdfConversionFidelityStatus.Degraded;
            }

            return lossWarnings.All(IsDeclaredSubstitutionWarning)
                ? PdfConversionFidelityStatus.FaithfulWithSubstitutions
                : PdfConversionFidelityStatus.Degraded;
        }
    }

    /// <summary>
    /// Builds a stable count summary for proof packs, logs, wrapper routing, and user-facing diagnostics.
    /// </summary>
    public PdfConversionReportSummary Summarize() {
        return new PdfConversionReportSummary(Warnings);
    }

    /// <summary>
    /// Throws when the report contains any conversion warning; otherwise returns the current report for fluent checks.
    /// </summary>
    public PdfConversionReport RequireNoWarnings() {
        if (HasWarnings) {
            throw new InvalidOperationException(CreateFailureMessage("PDF conversion produced warnings.", Warnings));
        }

        return this;
    }



    /// <summary>
    /// Throws when the report contains error-severity conversion warnings; otherwise returns the current report for fluent checks.
    /// </summary>
    public PdfConversionReport RequireNoErrorWarnings() {
        PdfConversionWarning[] errors = Warnings
            .Where(static warning => warning.Severity == PdfConversionWarningSeverity.Error)
            .ToArray();
        if (errors.Length > 0) {
            throw new InvalidOperationException(CreateFailureMessage("PDF conversion produced error warnings.", errors));
        }

        return this;
    }

    /// <summary>
    /// Creates an independent, read-only snapshot of all warnings currently visible through this report.
    /// </summary>
    public PdfConversionReport Snapshot() {
        var snapshot = new PdfConversionReport();
        snapshot._warnings.AddRange(Warnings);
        snapshot._isReadOnly = true;
        return snapshot;
    }

    /// <summary>Adds one warning to the report.</summary>
    public void Add(PdfConversionWarning warning) {
        Guard.NotNull(warning, nameof(warning));
        EnsureMutable();
        _warnings.Add(warning);
        _version++;
        _recorded++;
        PdfOutputDiagnosticScope.Capture(this, warning);
    }

    /// <summary>Adds all warnings from another report.</summary>
    public void AddRange(IEnumerable<PdfConversionWarning> warnings) {
        Guard.NotNull(warnings, nameof(warnings));
        EnsureMutable();
        foreach (PdfConversionWarning warning in warnings) {
            Add(warning);
        }
    }

    /// <summary>Adds shared text encoding diagnostics as conversion warnings.</summary>
    internal void AddTextDiagnostics(IEnumerable<PdfTextEncodingDiagnostic> diagnostics, string converter = "OfficeIMO.Pdf") {
        Guard.NotNull(diagnostics, nameof(diagnostics));
        foreach (PdfTextEncodingDiagnostic diagnostic in diagnostics) {
            Add(diagnostic.ToConversionWarning(converter));
        }
    }

    /// <summary>Adds missing-glyph diagnostics from an embedded-font fallback plan as conversion warnings.</summary>
    internal void AddTextFallbackPlanDiagnostics(PdfTextFallbackPlan plan, string converter = "OfficeIMO.Pdf") {
        Guard.NotNull(plan, nameof(plan));
        AddTextDiagnostics(plan.Diagnostics, converter);
    }

    /// <summary>Adds shared text shaping diagnostics as conversion warnings.</summary>
    internal void AddTextShapingDiagnostics(IEnumerable<PdfTextShapingDiagnostic> diagnostics, string converter = "OfficeIMO.Pdf") {
        Guard.NotNull(diagnostics, nameof(diagnostics));
        foreach (PdfTextShapingDiagnostic diagnostic in diagnostics) {
            Add(diagnostic.ToConversionWarning(converter));
        }
    }

    /// <summary>Adds shared embedded-font diagnostics as conversion warnings.</summary>
    internal void AddFontDiagnostics(IEnumerable<PdfFontEmbeddingDiagnostic> diagnostics, string converter = "OfficeIMO.Pdf") {
        Guard.NotNull(diagnostics, nameof(diagnostics));
        foreach (PdfFontEmbeddingDiagnostic diagnostic in diagnostics) {
            Add(diagnostic.ToConversionWarning(converter));
        }
    }

    /// <summary>Clears warnings from a previous conversion run.</summary>
    public void Clear() {
        EnsureMutable();
        _warnings.Clear();
        _linkedReports.Clear();
        _version++;
    }

    /// <summary>Counts findings recorded or buffered for this report. It only grows, so an unchanged count means none were.</summary>
    internal long RecordedCount => _recorded;

    internal void NoteBuffered() => _recorded++;

    internal void LinkReport(PdfConversionReport report) {
        Guard.NotNull(report, nameof(report));
        EnsureMutable();
        if (ReferenceEquals(this, report) || _linkedReports.Contains(report)) {
            return;
        }

        _linkedReports.Add(report);
        _version++;
    }

    internal void ClearLinkedReports() {
        EnsureMutable();
        _linkedReports.Clear();
        _version++;
    }

    private void EnsureMutable() {
        if (_isReadOnly) {
            throw new InvalidOperationException("The conversion report is an immutable result snapshot.");
        }
    }

    private static string CreateFailureMessage(string message, IReadOnlyList<PdfConversionWarning> warnings) {
        if (warnings.Count == 0) {
            return message;
        }

        return message + " First warning: " + warnings[0].ToString();
    }

    private static bool IsDeclaredSubstitutionWarning(PdfConversionWarning warning) =>
        warning.Code.EndsWith("FontFamilySubstituted", StringComparison.OrdinalIgnoreCase) ||
        warning.Code.EndsWith("FontSubstitution", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(warning.Code, "native-font-family-slot-exhausted", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(warning.Code, "font-family-substitution", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(warning.Code, "unsupported-font-ligature-substitution", StringComparison.OrdinalIgnoreCase);
}
