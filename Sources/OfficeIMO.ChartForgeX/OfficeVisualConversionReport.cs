namespace OfficeIMO.ChartForgeX;

/// <summary>Describes fidelity decisions made while converting one visual artifact.</summary>
public sealed class OfficeVisualConversionReport : OfficeConversionReport {
    private readonly List<OfficeDiagnostic> _diagnostics = new List<OfficeDiagnostic>();
    private readonly IReadOnlyList<OfficeDiagnostic> _readOnlyDiagnostics;

    internal OfficeVisualConversionReport() {
        _readOnlyDiagnostics = _diagnostics.AsReadOnly();
    }

    /// <summary>Gets whether the OfficeDrawing result retains vector content.</summary>
    public bool IsVector { get; internal set; }

    /// <summary>Gets whether the adapter used ChartForgeX PNG output instead of the imported SVG scene.</summary>
    public bool UsedRasterFallback { get; internal set; }

    /// <summary>Gets the number of SVG features the Office drawing importer could not represent completely.</summary>
    public int UnsupportedSvgFeatureCount { get; internal set; }

    /// <summary>Gets category-preserving visual conversion diagnostics.</summary>
    protected override IReadOnlyList<OfficeDiagnostic> GetDiagnostics() => _readOnlyDiagnostics;

    /// <summary>Gets whether the conversion approximated or omitted source semantics.</summary>
    public override bool HasLoss => _diagnostics.Exists(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

    /// <summary>Throws when the conversion reported possible fidelity loss.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("ChartForgeX visual conversion reported possible fidelity loss. Inspect Diagnostics for details.", this);

    internal void Warn(string code, string message, OfficeConversionLossKind lossKind, string? location = null) {
        _diagnostics.Add(new OfficeDiagnostic(
            code,
            lossKind == OfficeConversionLossKind.None ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
            message,
            location,
            "OfficeIMO.ChartForgeX",
            lossKind));
    }

    /// <summary>A copy of this report with one more finding, for a placement that loses fidelity the conversion kept.</summary>
    internal OfficeVisualConversionReport With(string code, string message, OfficeConversionLossKind lossKind) {
        var copy = new OfficeVisualConversionReport {
            IsVector = IsVector,
            UsedRasterFallback = UsedRasterFallback,
            UnsupportedSvgFeatureCount = UnsupportedSvgFeatureCount
        };
        copy._diagnostics.AddRange(_diagnostics);
        copy.Warn(code, message, lossKind);
        return copy;
    }
}
